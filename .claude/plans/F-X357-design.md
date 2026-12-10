# F-X357, full styles publication in its actual destination namespace scope

**Status**: completed
**Sprint**: S96.1
**Size**: M
**Depends on**: F-X342
**Test gate**: regression

Current governing design is the 2026-11-21 section below, following clean full-family contract pass2 and Q410 correction. Earlier revision bodies and prototype checkpoints are retained as historical evidence and do not override that section. Formal design status is approved after the adopted independent sole-plan reconciliation and INT batch disposition.

## Current local implementation readiness, 2026-11-28

Implementation is locally qualified and ready for workflow preparation. Final sprint acceptance remains pending and the plan stays approved. The current governing contract and its adopted INT rulings remain authoritative. Earlier revision checklists and proposal labels below are preserved history, not current readiness claims. The historical worker-only plan annotations are preserved verbatim in .claude/scratch/F-X357-prepare-plan-reconciliation-20261128/worker.before.md and must enter final custody. They do not replace newer canonical decisions.

### Current local implementation checklist

- [x] Claim Base69c4af79 and completed F342 provider ancestry confirmed.
- [x] Implement all165 field dispositions,23 nested projections, actual ownership/copy callbacks and one-or-two-reader/error/drop policies, with bounded actual Native24/28/31 evidence and its recorded limits.
- [x] Implement the selected-root namespace exception, exact tuple/Core QName API and both real lower/Native consumers. Update all four contracted HLD files.
- [x] Retain actual OLD32 behavioral RED and fixed34 GREEN, public selected-buffer and unit/error checks, and Native36/37/39 consumer qualification with explicit source applicability.
- [x] Complete all16 isolated fault policies, independent first-frontier classification and exact restoration. Native40 records73 actual children and a restored25 all-zero batch.
- [x] Complete independent full working microscope through pass3 with zero defects, smells and nitpicks, including the equivalent lint repairs.
- [x] Pass actual scoped strict Clippy3 for all three changed crates, final workspace formatter check, prose,26 generated adapters and diff whitespace. Prior functional/fault evidence is consumed only through the independently assessed equivalence bridge.

### Current final acceptance and integration debt

- [x] Prepare and validate the structured worker handoff, integrate through /integrate-feature --batch, preserve custody and record the reviewed checkpoint.
- [ ] Run final integrated /verify --full and every named risk rider, with deterministic49 XML/render comparison and exact reviewed namespace-deletion deltas. Never re-record baselines.
- [ ] Complete actual Word/schema, installed binding/resource and native-oracle obligations in their approved integrated union, including the separately scheduled F286 quiet-window campaign.
- [ ] Complete the authorized hosted CI gate, three-host SemVer union, final version bump, sprint review and close through their owning workflows.
- [ ] Write final delivery ledgers and complete final plan status only after actual acceptance. No release or publication is implied.

Private revision5 normal design candidate. The appended r5 mechanism and material-amendment recommendations govern reservation/API details. Q-F357-2a is INT-adopted direction only, not numerical allowance, Source/API or design approval.

Private revision4 historical candidate body follows. The appended r4 source investigation governs the admission and selector details below. INT adopted B1 and B3 as draft directions only, not API, Source or design approval. The r3 public signatures remain proposals. This revision incorporates r3 byte-for-byte apart from this opening label and this appended continuation. R3 remains immutable.

Private revision3 historical candidate body follows. No source/prototype/build/test execution or independent approval is supplied. R1 and partial R2 remain immutable. This revision recommends an explicit preservation exception and an additive concrete public seam for INT consideration. Neither is approved by writing this candidate. B1-B4 below distinguish a proposed mechanism from the actual evidence still required before approval.

## Problem

`CT_Styles::to_xml` writes a canonical w/r-bound root and then replayed defaults, root extras and styles (`crates/rdocx-oxml/src/styles.rs:1792`). Namespace-closed retained roots can repeat declarations already supplied by their actual parent. Native then restores root attributes after this writer (`crates/rdocx/src/document.rs:2944`, `:32273`). A syntax-only generated-origin test is impossible: an original producer can write the identical declaration.

The historical F343 witness reports30redundant declarations, not a current F357 execution. Canonical styles source remains ce49b505, lower text893dc32e and pPr9691f6d3. Current Native709f7324 and field88669238 include newer integrated work and must not be replaced by any old prototype. SOURCE-PINS.json records complete hashes and the actual research HEAD. F342's approved9045d213 contract is still a required implementation provider. No current F357 fixed source exists.

## Spec reference

- `docs/hld/04-opc-and-packaging.md:149`, XML character admission and opaque preservation, including the paragraph at :162 distinguishing Native decimal whitespace escaping from low-level namespace value output.
- `docs/hld/04-opc-and-packaging.md:1845`, retained property owners and table-style typed publication, qualified source and schema position.
- `docs/hld/03-architecture.md:32`, Shared styles and cell edits, actual parsed cache, authored snapshot, conservative serialization and pure append.
- `docs/hld/10-bindings-spec.md:773`, staged style edits, duplicate style-ID resolution and preserved latentStyles/foreign attributes.
- `docs/hld/10-bindings-spec.md:1647`, StyleBuilder and five table-style property layers, unchanged units and callable surface.
- `docs/hld/14-development-backlog.md:9851`, F357 full-writer acceptance and F342 prerequisite. Its current generated-only wording needs the explicit amendment below before this alternative can be approved.
- `.claude/plans/F-X342-design.md:76`, surgical modeled property-child namespace exception and every-other-byte preservation. This is a precedent, not evidence that F357 has its shared API or Source proof.

## Approach

### B1, explicit selected-root exception rather than generated-origin inference

Recommend changing the F357 byte contract to: at full style publication only, an actual qualified modeled style/default/property replay root may omit a namespace attribute, whether producer-written or closure-added, when its actual emitted parent already binds exactly that prefix to the same decoded URI. Default namespace is its own prefix. Another prefix with the same URI is insufficient. A missing binding, different URI, required rebinding or ambiguous namespace context retains the declaration.

Deletion is lexical and limited to that attribute plus one immediately preceding XML whitespace separator. Attribute name/value/delimiter boundaries must be validated against the actual opening bytes, including single/double quotes and entities. A legal separating tab, CR, LF or space is removable as one byte, with all other spacing retained. Missing or ambiguous separators cause qualification decline, never guessed slicing. Multiple omissions are sorted and checked disjoint before compaction. Preserve every other byte of the conservative provider writer's output: quotes, entities, unrelated attributes, remaining whitespace, descendants, comments, unknown XML and child order. No QName rewrite or value re-escaping is performed by F357. Earlier changes made by the actual F342 provider retain their own attribution. F357's preservation comparison starts from that provider's actual conservative output, not an earlier product revision.

There is no generated-origin flag, byte-equality owner key, model sentinel or private field added to an existing public model. Literal root extra_xml, foreign/unqualified roots, unprojected scalar extras, unselected duplicate owners and unknown conditional regions are excluded, including their descendants. Read/source/fragment writers remain conservative even under an ambient publication frame. Low-level full CT_Styles publication intentionally changes. Plain Native open/save of an unchanged proved model remains exact.

### B2, writer-owned plan and unchanged Native root/error stage

Recommend one new opaque concrete type in the existing styles module and the following exact additive low-level Rust surface, pending explicit API approval and prototype proof:

```rust
#[doc(hidden)]
pub struct StylesPublicationPlan { /* private bytes and emission records */ }

impl CT_Styles {
    #[doc(hidden)]
    pub fn full_publication_plan(&self) -> Result<StylesPublicationPlan>;
}

impl StylesPublicationPlan {
    pub fn conservative_xml(&self) -> &[u8];
    pub fn into_namespace_plan(
        self,
        publication: Option<Vec<u8>>,
    ) -> Result<(Vec<u8>, Vec<std::ops::Range<usize>>)>;
}
```

These are proposed public items, despite doc-hidden. The opaque type has no public fields, literal constructor, Clone or Default contract. The returned borrow ends when the caller consumes the plan. Each plan is tied to one actual emission, not reusable across model versions or operations. No crate-root re-export, Python binding, stub, WASM API, new module, file, trait, generic parameter or error enum is needed. The type is an owned emission proof and policy implementation, not a forwarding wrapper. Two current consumers justify it: existing CT_Styles::to_xml and Native flush_to_package_in. No existing callable is being renamed or claimed to have this behavior already. Final F321/three-host union must account for the additive rdocx-oxml surface and intentional output contract. No version is selected here.

`full_publication_plan` executes the existing conservative writer, in its existing order, and retains the resulting Vec plus private records for actual emitter-selected roots. Existing writer errors remain Result<OxmlError>. Recording/qualification must not introduce an earlier parser error on previously accepted raw state. Existing public CT_Style::to_xml and CT_DocDefaults::to_xml signatures and conservative fragment behavior remain unchanged.

`conservative_xml` borrows that actual Vec for the existing Native root replay. `into_namespace_plan` consumes the plan. None selects its own original conservative Vec. Some takes ownership of the actual already root-replayed Vec. The method returns that selected buffer UNCHANGED plus sorted disjoint physical deletion ranges. The only qualified alternate publication shape has the exact original bytes before the styles opening tag and after its closing delimiter, with only that opening tag replaced. Body comparison is byte-exact, never a hash-only or text-equality ownership certificate. Rebase recorded body coordinates by the checked root-length difference. For any other byte change, missing root boundary or ambiguous scope, return Ok with the supplied bytes and no omissions, rather than normalize a lookalike or introduce a new parser refusal. An empty supplied Vec is not None and remains an empty unproved Vec.

The method is fallible for actual existing operation/backend admission and writer transport failures, using the existing OxmlError type. Namespace qualification failure is instead Ok with no ranges for the affected subtree. Reserve before actual plan allocation or copying. A returned error consumes/drops both owned buffers and installs no model/cache. This fallibility is essential: an infallible Vec-returning helper cannot truthfully charge a refusing active operation. The method parses only actual root/ancestor/eligible opening tags needed by its recorded ownership tree. Unknown raw descendants are not walked for cleanup. A malformed or duplicate namespace attribute, unresolved eligible QName or unusable lexical boundary makes that root/subtree ineligible. Preserve its bytes. This is an optimization decision, not a replacement XML validator. Existing full-writer or mandatory Native parser errors still happen where they happen today. Do not turn a successful standalone unsafe/raw writer into a new validation API. Positive admitted eligible roots must not be silently dropped from coverage: such a decline is a failed acceptance test, even though bytes remain safe.

The low-level consumer calls into_namespace_plan(None), then compacts all returned ranges in the moved conservative buffer. Native borrows conservative_xml into its root-replay routine, preserving the existing actual new-root allocation, then calls into_namespace_plan(Some(root_replayed)). With no old root it calls None. When Some is used, the consumed plan drops its original full Vec and all selection-only records before returning the replacement Vec and omission list. The old buffer therefore does not remain live across conservative/reference/final parsed-model growth. None performs no whole-buffer clone. No hidden retained plan/cache is created.

Keep retain_styles_root_attributes in Native. A private signature change to borrow the conservative input instead of consuming it is proposed solely to keep the plan's exact body alive through range calculation. Preserve its current decoding, fixed w/r checks, decimal whitespace escaper and Error::Other versus Error::Oxml mapping. Writer failure still precedes root replay failure. No new StylesPublicationError is proposed. Do not move Native escape policy to push_attribute_value or infer a final declaration from an ambient scope.

### Concrete emitter recording mechanism

Use a private optional recorder through shared existing writer/merge bodies, not a second model serializer. Existing public fragment writers invoke those bodies without a publication recorder. The new full-plan writer invokes them with one. Record the actual Start/Empty opening byte span, complete emitted subtree span, nearest recorded physical ancestor and selected-role identity at the point that branch actually writes it. Raw transport can attach only the qualified subspans established by that branch's existing physical owner selection. Rebase local records when a real temporary merge buffer is appended. Omitted/cleared branches produce no record.

Generic Write sinks do not expose positions. The concrete proposed full-plan-only sink is a private StylesPublicationOutput owning Vec bytes and a shared concrete write cursor. Its std::io::Write implementation advances that cursor only for actual successful byte writes. The recorder reads the cursor before/after actual events or raw copies. This is additional position/ownership observation, not an inferred serializer length or a wrapper that merely forwards. Existing fragment callers retain their present sinks. Merge buffers used by a recorded path use the same concrete sink with local coordinates, and return local records along with their actual bytes to the parent. No new trait or generic is introduced. This machinery and its actual allocation/work admission are an explicit prototype blocker until demonstrated on both real consumers.

At each recorded root, construct the actual parent scope before considering local declarations. A retained local declaration is either kept and installed or removed only because it equals that parent binding. Both choices have identical effective scope for eligible descendants. Local rebinding always wins over farther ancestors. If any parent scope cannot be proved, keep that subtree. The root opening supplied by Native is already real output, so x/mc/alias declarations added there may qualify children. A future declaration not yet emitted cannot do so.

### Emitted membership, not generic XML cleanup

| Emission family | Exact selection and record boundary | Exclusions |
|---|---|---|
| Full styles part | One canonical root, records for actual defaults and each emitted model style | Every literal CT_Styles.extra_xml record and all its descendants |
| CT_Style root | Actual emitted w:style, its typed extra_attributes as already escaped | No inference from a Word-looking raw root extra |
| Scalars | preserved_modeled_xml uses FIRST matching rank. Only that emitted scalar root for ranks0,2..11, if actually selected/written and qualified | Aliases rank1, other unprojected raw ranks, unselected snapshots and foreign roots |
| Style pPr/rPr | style_property_bytes selects LAST qualified direct group in its rank, including an unchanged retained or changed merged selected root | Earlier retained duplicates, foreign groups and removed owners |
| Defaults | Actual docDefaults root, LAST qualified direct rPrDefault/pPrDefault and LAST qualified property inside each selected wrapper | Earlier wrappers/properties, foreign roots and opaque peers |
| Base table layers | Actual modeled tblPr selected by table_properties/table_properties_original/table_properties_xml, and actual typed trPr/tcPr writers | Missing/unselected raw extras and unknown payload |
| Conditional styles | Each actual vector entry with region Some, its actual outer root and selected five projected layers, in current order | region None returns raw_xml unchanged, no descent. Duplicate layer ownership follows actual parser assignment, never guessed by rank |
| Known property particles | Only concrete qualified children actually projected/selected by the existing property writer or merge, including scalar and border carriers | Opaque descendants, earlier retained duplicates and unknown child names |

Actual anchors: styles.rs:192, :2455, :843, :1575, :1622, :549 and :2290. For changed property merge, the existing selected map at merge_defaults_property_root owns the last qualified direct name. Its scalar and border branches include records only for that selected semantic owner. Existing emission/deletion of earlier duplicates is not changed. For unchanged selected raw property replay, derive this map with the same private selection routine shared with the changed merge, then restrict further to children actually projected by the existing property model. Do not introduce a broader hard-coded local-name list. Distinct parsers can have distinct duplicate semantics.

The exact property-child selector extraction, including table layers and border subowners, must be shown in the prototype before approval. This is a named mechanism gap within B2, not permission to use a generic descendant walker or silently omit a family. A root-only shortcut that leaves generated known-child closures behind fails A5.

### B3, conservative classification before any deletion

Keep styles_differ_from_part and its mandatory cache/source read and error ordering first. For changed output:

1. Build the actual conservative plan. Perform existing Native root replay. The writer and root stages retain their current order/errors.
2. Parse the conservative final-root bytes and establish their existing serialization proof before optional append classification. Do not substitute an authored model or normalize before this read.
3. Call unchanged appended_styles_source_ranges with those bytes/models. Its actual count, typed equality, root shape, source identity, byte scans and source.len()+suffix.len() <= serialized.len() tests remain. Consume the actual F343 marked-source repair when present. This draft does not copy it or require it as a formal dependency.
4. If append declines, apply every eligible omission to the full conservative bytes in place. If bytes changed, perform an actual final read and actual serializability check. Install only that actual parsed model/proof. Keep the authored emitted_model snapshot only under the existing same-model conditions, never as an actual-read substitute.
5. If append qualifies at physical suffix s..e and insertion i, choose only deletion ranges wholly inside that generated suffix. No range crossing either boundary is applied. No old source prefix or old generated-prefix range is normalized. Read the suffix-only-normalized full generated bytes as the actual reference. Establish the reference's actual serializability proof.
6. Let R be deleted suffix bytes, N the conservative generated length, L the source length and S=e-s. New suffix is s..e-R and full-buffer length is N-R. The original classifier proved L+S <= N. Therefore L+(S-R) <= N-R. Preserve the identical gap. No padding, capacity widening, extra quota or eligibility expansion is involved.
7. Move the actual normalized suffix to i within that same owned buffer, copy exact old source prefix/tail and truncate to L+S-R, as the existing implementation does. Parse the actual append. It must equal the actual suffix-only-normalized full reference, including retained lexical model state. Do not compare it to a fully normalized old prefix. On mismatch retain the existing atomic refusal, do not forge a successful cache.
8. The actual append reread becomes self.styles and parsed cache, emitted_model=None as today. The proof must apply to this actual resulting model. Drop the conservative parsed model after classification once no longer needed, before building a distinct normalized reference when possible. Reference and appended actual parses necessarily coexist for equality and their real memory/work is admitted. An Arc clone or reuse of an exact already performed read is not a new parse, but an authored snapshot is never such a read. No duplicate final read is needed if byte/model identities prove an already performed read is exactly the required one. Counts record real work, not fixed constants.

When no deletion applies, preserve today's read/serialization count and behavior. A genuine over-bound input still takes full fallback. The already existing trailing-comment fixture at document.rs:62843 and writer/root/source first-error tests at :62872 remain actual controls. A smaller normalized full reference cannot retroactively change the conservative classifier's domain.

### Source and operation boundary

No read or plan grants Source/Field/writer authority. The plan is operation-local generated output, not retained Original input, a shared Source or an ingress receipt. Record every actual emitted byte, root-replay buffer, opening-tag/namespace scan, span record, deletion-plan allocation, compaction copy and mandatory parse/proof in the same active ordinary/template operation. Peak lifetimes are explicit: original emission Vec plus records during writing, original plus actual replacement Vec during root replay and exact prefix/tail comparison, then only selected Vec plus deletion ranges before any parsed-model growth. Each record is per actual emitter-selected root, not one record per byte or opaque descendant. Opening tags are qualified once per record, and exact body comparison is one linear byte comparison, not repeated subtree materialization. Deletions are compacted once left-to-right with checked disjoint ranges. Nested temporary merge records are rebased once when their actual buffer is moved/copied into its parent and released after flattening. All actual scans and metadata allocations still count, even when no deletion qualifies. Reservations must precede their actual allocations/copies. No fresh allowance, quota widening, hash-only origin, long-lived plan cache or success-on-refusal is allowed.

Current Native TemplateMainWriter at document.rs:11154 owns the real ScopedWordOperation, but the styles flush at :32265 is shared with ordinary saves and calls CT_Styles directly. FieldXmlEmission::reserve_inner_xml at text.rs:6150 is crate-private and only charges enabled Field output. It is not an established styles/publication admission API. Do not call a disabled Field meter and claim the new plan is paid. Exact existing backend calls and admissible charging for these new materializations must be identified and executed in a separately authorized Source phase. If no existing route admits the work, this proposal is blocked and requires explicit contract revision, not an unmetered implementation. No new Source API is selected here.

## Consumer map

| Consumer | Callable and disposition | Proof required |
|---|---|---|
| OXML full part | CT_Styles::to_xml internally consumes the proposed plan, full selected-root exception | Same model and exact permitted deletion ranges, second full serialization stability |
| Native ordinary | Existing StyleBuilder/set_style/add_style/set_default_style/remove_style and save | Actual writer/root/append/full/cache stage and held/fresh/reopened facts |
| Native template | flush_to_package_in(Some(TemplateMainWriter)) | Same namespace policy and actual active-operation refusal, no renewed work |
| Fragment/source | Existing CT_Style::to_xml, CT_DocDefaults::to_xml, field.rs fragment_style_numbering_projection | Conservative exact source/fragment semantics and ambient/unwind isolation |
| Python | Existing style mutation/save through Native, no new binding or stub | Final installed callable mutation and package output, not a Rust-only parity claim |
| CLI/WASM | Existing package publishers consume Native output | Final integrated union, no new style editing API claimed |

## Behavior contracts and compatibility

All existing model fields remain unchanged, including literal construction. No new public setter/getter or numeric conversion is added. Heading1 before0 to241twips is the existing meaningful full-edit witness. Existing style graph validation, duplicate style IDs, omission/clear, live handles and staged atomicity remain. Every form of actual parse/root/serializability error keeps its current boundary. New namespace qualification declines conservatively rather than validating arbitrary raw state.

Output changes intentionally include a producer-written redundant declaration on a SELECTED modeled root. That is a changed byte-preservation exception, not proof it was generated. Other output deltas are forbidden unless already independently attributed to the actual F342 provider. Required foreign/rebound namespaces and unknown/unselected bytes are exact. Same prefix plus same URI protects element/attribute names and QName-valued tokens without interpreting or rewriting arbitrary token strings.

## Dependency readiness

F342 must be actually reviewed/integrated at its genuine LOCAL provider checkpoint before claim/start. Its current approved plan is not implementation completion. Re-pin actual source at prototype and claim, preserving current F331/F334/Q88/F337/F340/F361 and eventual F364 changes. F343 composes with this work but owns separate offsets/marked append, F355 owns body replay and F359 owns TOC target growth. Do not add a dependency cycle or transplant their private files.

## Acceptance criteria

| ID | Required actual observation | Evidence now |
|---|---|---|
| A1 | Paired low-level/Native unmarked full publication removes exactly redundant eligible root declarations | Unperformed |
| A2 | Same-prefix/URI only, default/alias/local shadow/required mc-xsi bindings retain correct scope | Source mechanism proposed, unperformed |
| A3 | Producer declaration exception exactly lexical. Unselected duplicates/foreign/root extras/unknown descendants exact | Explicit new contract recommendation, unperformed |
| A4 | Conservative direct fragments, comparison and Source under absent/unrelated frames/unwind unchanged | Current callable paths inspected, prototype pending |
| A5 | Defaults/scalars/all five base and conditional layers, changed/unchanged/clear/duplicate selectors reach actual emitter records | Selector integration hard gate B2 |
| A6 | Public existing-style 0to241twip edit proves full branch, exact getters/XML and reopened stable values | Original proposed witness, not executed |
| A7 | Append classifier sees conservative bytes. Suffix-only omissions preserve source and exact length domain, including marked/over-bound controls | Algebra above, actual composition unperformed |
| A8 | Actual conservative/reference/final reads, equality and cache/proof roles, both first-error and atomic refusal | Backend/source proof pending |
| A9 | Only demonstrated existing expectations re-pinned with paired actual differences, meaningful mutants/restores | No re-pin selected |
| A10 | Actual F342 provider versus candidate49sample outputs, every additional intentional leaf delta declared/reviewed, baseline immutable | B4 unperformed |

## Test plan

Before approval, use an explicitly authorized own export/target on actual F342 source or exact approved prototype composition. Current phase performs none of these. Add asserting regressions only to existing styles.rs/document.rs modules and existing Native regression entrypoint. Run actual claim Base semantic RED before product edits, not missing-symbol/compile failure. Capture complete inputs, build profile, artifacts, child exits and assertions. Current inspected source is not an execution qualification.

Test crossed axes: zero/one/many styles/defaults, parsed/fresh, scalar-FIRST/property-LAST/default-LAST duplicates, all five property layers, known/unknown conditional region, unchanged/edited/cleared child, retained border/scalar merge paths, aliases/defaults/entity namespace values, foreign and opaque same-local-name controls, required rebindings and token namespaces, single/double quotes and multi-space separators. Include malformed raw states the standalone writer currently accepts, preserving existing result/error instead of adding broad validation.

Exercise native full forced edit, eligible append, missing/replaced/cache-hit sources, emitted model versus actual parse, repeated full edit/save, reopen, held handles, ordinary/scoped operation and sticky/foreign/generated Source refusal. First-error controls combine broken writer plus broken source root, malformed source before changed writer and newly ineligible namespace roots. Decimal tab/LF/CR escaping on restored root attributes must remain exact. Low-level fragment/direct comparison must remain conservative even when a full publication scope is active.

Run strict affected all-target/all-feature checks/Clippy, fmt, prose/adapters and diff checks once on frozen final local candidate. Full test binaries, installed bindings/native/Word/schema/CLI/WASM and hash49/CI/three-host/F286 final source union remain final integrated gates. No per-story broad rerun, performance or native-app claim is invented.

Meaningful proposed mutants, all UNEXECUTED: K1 skip defaults roots. K2 skip style property roots. K3 miss unchanged table/known conditional route. K4 miss merged scalar/border child. K5 include unknown/root-extra or earlier duplicate. K6 compare URI without prefix. K7 ignore nearest-parent rebinding. K8 normalize Source/direct fragment or leak context. K9 use producer-origin guessing instead of selected-root exception. K10 classify normalized bytes first or widen bound. K11 normalize old append prefix or compare to fully normalized reference. K12 skip actual final parse/cache equality. K13 change Native whitespace escaping or writer/root error order. K14 fail root-delta rebasing/body equality. K15 bypass operation admission. Each requires its actual counterexample, successful compile, asserting semantic kill or honest equivalence report, and exact restoration. No fixed kill count is promised from source inspection.

## Hash harness, B4

Do not claim unchanged. On actual F342 provider output generate and pin all49entries once in deterministic mode, then compare candidate output by every XML leaf and rendered artifact without modifying baselines. The candidate declaration is a set of exact namespace-attribute deletion ranges on eligible styles roots. Record producer versus closure origin only as historical attribution where known, not a permission test. Any changed property value, unknown byte, schema position, append-source prefix or render must block until separately explained/reviewed. F342's own two declared leaf changes stay separate. Literal checker exit1 is still a mismatch, even when an independent expected-delta review later accepts the named intentional changes. No digest or changed-leaf list can be manufactured read-only.

## HLD impact

- docs/hld/14-development-backlog.md: explicitly amend F357 generated-only wording before approval. Proposed wording: full styles publication may omit a namespace attribute on an actual selected qualified modeled style/default/property replay root when the actual parent already binds that prefix to the same URI, including an original redundant producer declaration. Every other byte and all unselected, foreign, opaque and Source/fragment forms remain exact. Retain all original public/source/append/delta gates.
- docs/hld/04-opc-and-packaging.md: add that precise exception to Word style source preservation, selected-owner/duplicate exclusions and conservative fragment behavior. Preserve the existing Native namespace-value escaper distinction.
- docs/hld/03-architecture.md: describe conservative writer/root replay first, exact emitter plan, suffix-only normalization after unchanged append classification, actual reread/cache equality and same-operation work.
- docs/hld/10-bindings-spec.md: intentional saved-byte behavior through existing Native/Python style edits, no new style facade signatures or unit/handle change. Name additive low-level plan API in packaging/API impact after approval, not as current callable reality.

## Risk routing

Parser/serializer and qualified placement, byte preservation and exact owner selection. Shared low-level/Native publication and conservative fragment exclusion. Actual final root, cache/read/source authority, allocation/mapping/operation work and immutable/mutable held facts. Published API surface/output behavior requires final SemVer union and declared exact deltas. No font/layout/unit policy change. No new crate/module/file/flag/trait/generic. Native/Word/schema parity is not inferred from parse/reopen.

## Implementation checklist

- [ ] INT explicitly adopts or rejects B1 exception, exact HLD14 wording and proposed additive API.
- [ ] Prove the two-consumer writer recorder, concrete selectors, final-root rebasing and accepted raw-state boundary on actual F342 composition.
- [ ] Close actual backend reservation/materialization/read/map accounting, no freework or new quota.
- [ ] Execute append/full/source/cache/error matrix and proposed discriminating variants, exact restoration.
- [ ] Produce exact sample/expectation delta inventory and independent review before verification, never baseline replacement.
- [ ] Obtain different-agent contract review and approval, then wait for actual F342 completion.
- [ ] Claim current Base, actual committed RED/fixed GREEN, HLD impact and strict scoped gates, independent microscope until0D0S0N.
- [ ] Prepare/integrate only via workflow. Final riders and delivery ledgers wait actual acceptance.

## Contract closure

B1 has a concrete recommended exception, not a solved provenance inference. B2 has concrete proposed public signatures, two existing consumers, emitter record construction, root/error policy and conservative refusal behavior. Exact selected-child integration and real Source/backend accounting remain HARD prototype blockers. B3 has a concrete sequencing/buffer/equality mechanism and length proof, not an executed eligibility result. B4 has a precise required comparison/delta policy, with no measured effects yet. This candidate is not approval ready. A complete mechanism proposal is not executed contract closure, public API approval or provider completion.

## Open questions

| ID | Recommendation | Status |
|---|---|---|
| Q-F357-1 | Adopt exactly the selected modeled-root exception above, align HLD14/HLD04. Stop claiming generated-only origin | Proposed, INT decision pending |
| Q-F357-2 | Use writer-only opaque plan and leave Native root replay/errors in Native. No stage error. Approve exact additive items only after both actual callers and backend proof | Proposed, mechanism prototype pending |
| Q-F357-3 | Classify conservative bytes first, suffix-only reference on append, same-buffer compaction and actual reread equality | Proposed, proof algebra only, executable composition pending |
| Q-F357-4 | Review only actual additional leaf deltas relative to real F342 output, retain49baseline and literal mismatch | Proposed, samples unperformed |

The user standing ruling permits INT to adopt recommendations without another user question. This author supplies no independent review or approval and must not review its own F357 design.


## Revision4, real backend and selector investigation

This is a normal READ-ONLY continuation, not a review. No implementation, Cargo, probe, target, canonical record or Source grant is supplied. R3 SHA2567cab88d79e2f5b10bc88a4ee3ce3fc271197c8e00d87523fe5eaddc5f59de9c8 and its handoverd24a377a remain unchanged. SOURCE-PINS.json governs current applicability. Native now includes actual F36478edd7bd. The old r3 Native709f7324 pin is historical. Never replace a current whole file from either revision.

INT adopted B1's exact selected-root lexical exception and B3's conservative-first/suffix-only mechanism as draft directions. Their tests remain unperformed. The additive plan API, new concrete recording sink, work mechanism and full contract remain unapproved. This section supersedes any reading of r3 as establishing a callable same-operation styles admission backend or an all-purpose child-LAST selector.

### Existing admission mechanisms, exact domain and limitation

| Existing seam | Actual input/work and refusal domain | Why it is not the missing styles admission bridge |
|---|---|---|
| ScopedWordOperation at lower document.rs:6052 | Original part views, current paragraph/text/Field membership, template datum identities, capture maps and one field_work | Its frozen model roots are Body/Paragraph/Field. No CT_Styles member or selected style source/plan owner exists in that registry. A borrowed styles part is not thereby a Field input. |
| reserve_template_text_copy at lower document.rs:6392 | Debits TemplateCopyWork after sticky Field refusal check | Its allowances are admitted JSON scalar occurrences or validated external callbacks at :6350 and :6372. Styles markup/metadata cannot be charged as selected scalar text or used to create scalar input. |
| WordOperationWork at text.rs:3057 | Constructor/normalization allowance, actual selected current/retained/stored Field facts, field origin map and output ledger | No styles catalogue or generated styles Vec is an admitted owner in this type. It is not a generic allocator budget. |
| reserve_source_publication_copy at text.rs:4152 | Actual WordSourceMap plus actual copied Field ranges and byte demand | Requires proven physical Field correspondence and role membership. A style-root deletion plan supplies neither. Do not construct a fake WordSourceMap or register styles bytes as Original Word/Field input. |
| reserve_publication_copy at text.rs:4843 | Forces an enabled Field output debit but grants no input | A forced debit without actual selected Field allowance is not a styles work budget. It can refuse unrelated valid style publication or borrow another Field's allowance. |
| FieldXmlEmission::reserve_inner_xml at text.rs:6150 | Enabled Field output only. Disabled returns false without charging | Calling it with an inactive emission is free work, not admission. Existing merge_*_in accepts an emission for actual Field paths, but ordinary styles invoke emission=None. |
| CT_Styles::from_xml at styles.rs:1702 | Existing Reader and actual typed parse, debug enter_word_part_parse(row2) | enter_word_part_parse at lower document.rs:201 is cfg(debug_assertions), can be inactive, records counts and has no refusal result. It is observation, not runtime reservation. |
| Native TemplateMainWriter at document.rs:11154 | The template route owns its real ScopedWordOperation | flush_to_package_in:32244 shares styles_differ_from_part:32265 with ordinary saves, which have no TemplateMainWriter. No implicit ordinary-style operation exists here. |

These facts establish a missing bridge, not an independent current product bug. No new Source finding or intake is asserted. The r3 statement that all styles plan work already has fallible same-operation admission must remain a hard blocker. Neither debug counters, a Vec capacity bound nor a disabled meter discharge it.

### Smallest resource contract recommendation

Do NOT add a new public Source/Field method merely to make this optimization look admitted. Preserve the existing Source/Field input set, finite allowance, foreign/sticky rejection and exact selected-output copies. Those mechanisms continue to guard their actual Word paths. A style normalization record or generated byte buffer must grant zero Original/current/Field/callback authority and cannot renew any allowance.

The smallest feasible direction is an explicitly approved STYLE-DOMAIN execution contract, owned by the already proposed operation-local StylesPublicationPlan and used by its two real consumers: low-level CT_Styles::to_xml and Native ordinary/template flush. Its bounded work is separately attributable to actual styles input/emission and actual selected roots, never credited into Source/Field. This would be a new private work mechanism and a clarified contract, not an existing callable backend. No additional public method or new public Source carrier is recommended at this point. Existing proposed Result-returning full_publication_plan/into_namespace_plan can carry checked arithmetic, allocation or actual approved domain-admission failure without inventing a stage error enum.

That recommendation does NOT yet discharge the stricter r3 all-work admission obligation. Before approval INT must explicitly decide whether this domain separation satisfies the unchanged source/resource contract. If it requires the same ScopedWordOperation ledger to admit styles materialization, current APIs cannot do it. A genuine new selected-styles-input/operation-work design would then be necessary, with frozen CT_Styles/current part identity, ordinary and template consumers, exact invalidation and no copied-output-as-input bootstrap. It cannot be silently supplied by F357, a fake Field or a template scalar. No exact new Source signature is approved or represented as implemented by this draft. Merely adding reserve_styles_work(bytes) would be insufficient because it has no input owner or allowance derivation.

Proposed domain mechanism, conditional on that explicit contract decision:

1. The existing conservative serializer still executes first in its original order. Observe actual writes/selected emission events through the private recorder. Do not move a new styles Source parse ahead of an existing writer/root error.
2. The plan owns one actual generated Vec and a finite emitted owner list. Grow a record only for an actual emitted selected opening, checked against the actual successful output cursor. No payload clone or emitted-record allocation for opaque descendants. Store physical ranges/indices, not one copied XML Vec per ancestor. Temp merge records remain local and rebase once when their actual output is appended.
3. Charge or otherwise enforce the approved style-domain reservation before each NEW metadata/namespace/deletion buffer allocation and new copy. Derive shape bounds from actual input/emitted events and exact finite pass count. Never call this Source input credit. Do not derive a quadratic allowance from cumulative output, or derive a larger budget by repeatedly normalizing/re-reading the same candidate.
4. Keep separate actual counters for conservative serialization, root replay, owner recording, opening/header scans, namespace decode/lookup, exact root prefix/tail comparison, omission planning, compaction and final/reference/append actual read/proof. They count real work and real retained memory. Counters alone are not admission, so a prototype must show the actual checked allocation/refusal seam if the approved contract requires one.
5. Preserve the r3 ownership lifetime: after actual Native root replay, consuming into_namespace_plan drops the old full Vec and selection-only metadata before model growth. Apply each omission once and release its list after compaction. Drop conservative parsed state after append classification when no longer needed. Reference and append parses coexist only for real equality. Reuse only the exact already parsed bytes/model, not an authored snapshot.
6. A finite constant-pass scan over owned openings and one exact body comparison is the goal, not a proved runtime bound. Namespace map cloning or repeatedly scanning all ancestor subtrees can become quadratic. The prototype must instrument actual cursor/lookup visits and payload copies on growing independent styles/default/property counts before any complexity claim. Use one scope stack and update/undo actual declarations at ordered enter/exit points. Do not clone a complete scope vector for every descendant.

No numeric coefficient, capacity reservation, allocation limit or new admission refusal has been selected or measured. A promised valid root cannot be skipped because the unproved work mechanism is inconvenient. Best-effort lexical fallback remains only for the existing ambiguous/raw acceptance boundary. A changed valid-input acceptance or first-error order requires a separately reviewed explicit decision. This work-domain direction is not a permission to ship unmetered work under the old claim that it was paid. Until these facts are executed and adopted, B2 stays blocked.

### Reusable property selection, exact source correction

There are four different things: typed assignment winner, surviving raw attribute carrier, retained duplicate replay, and physical output ordering. They must not be collapsed into a single FIRST/LAST rule. The following actual helpers can be reused or factored in existing files. Proposed signatures below are private/crate-private helpers, not present public APIs.

| Owner | Existing computation and source | Concrete reuse/refactor for the plan |
|---|---|---|
| Style scalar | preserved_modeled_xml:2455 uses find on rank | Keep FIRST rank exactly. Record the chosen emitted scalar root at write_style_string/toggle/priority, not all raw rank entries. Qualified eligibility is additional omission proof only, not parser admission. |
| Style pPr/rPr group | style_property_bytes:192 walks qualified source groups, retaining LAST index | Extract that exact computation into one private selected_style_property_source function returning Option<usize>. Both existing merge/write and recorder use it. Earlier copied groups get no F357 record. |
| Defaults wrappers/properties | merge_defaults_source:1622 and merge_defaults_property_wrapper:1575 assign the last qualified index | Factor the exact direct optional-child selection into concrete functions for these actual two consumers. Preserve Start/Empty and no-owner insertion/clear policy, including wrapper/unknown ordering. |
| rPr style scalar projection | parse_style_rpr:903 has a real finite set of leaves projected via an empty-header form, with all other children copied | Factor this existing leaf predicate and use it both in parse_style_rpr and recorded unchanged/changed style-rPr ownership. Do not replace it with every known run-property local name. A known broader CT_RPr field is not automatically one of this particular style merge's projected leaves. |
| Changed pPr/rPr root | merge_defaults_property_root:1378 builds previous/supplied/order/changed and LAST direct source index per qualified name | Extract one private qualified direct-source selection map and share with unchanged retained root classification. Apply actual property-parser slot ownership as well. Map membership alone is not typed projection: defaults_owned_child_name accepts any qualified Word local name. |
| pPr border/tabs carrier | modeled_source_index:1381 in paragraph_properties.rs reverse-selects flagged carrier indices. write_ppr_raw_before:2340 treats border merge, selected tabs, unselected tabs and other retained raw differently | Reuse exact actual selected indices and branch identity. Earlier unselected tabs/borders keep their F357 bytes. A selected merge's output root/selected descendants can record local spans. Existing clear/update behavior is not changed by merely adding a record. |
| Modeled toggle carriers | properties.rs:305 record_modeled_toggle_candidate turns older carriers into duplicate flags before installing the new carrier. replay_modeled_toggle_raw:297 and modeled_toggle_attributes:375 decide which raw bytes replay and which attributes feed the generated event | Use these existing flags/functions. Normally parsed states have one surviving attribute carrier. effective_ppr_raw_position:2399 and effective_rpr_raw_position:2729 find the first carrier as an output anchor. That is NOT proof that semantic values select the first physical duplicate. Public hand-constructed metadata still gets today's exact behavior. Record the actual selected generated event, not a swallowed attribute carrier or replayed duplicate. |
| Paragraph border semantic edges | style_border_semantic_key:1203 collapses start/left and end/right. write_style_border_source:1257 builds last semantic key positions for insertion logic | Share that key/last-index map. During the actual source loop preserve existing merge/deletion arguments. Its current changed-edge branch passes selected=true while updating multiple physical edges, so that flag is NOT a sufficient F357 membership oracle. Enumerate actual source indices and record only the selected semantic physical owner without altering the preexisting updates to other edges. |
| Direct border object | CT_BorderEdge::write_xml_in at borders.rs:294 merges actual selected source through styles helpers and emits the resulting event | Attach recorder to actual existing merge/output, preserving the old required Start-form source guard. Do not normalize every border-looking raw element or broaden Empty/source admission. |
| Base tblPr | styles.rs:663 uses table_properties_original/model equality, then raw table_properties_xml or actual typed writer. parse_style_table_properties:2195 delegates the real tblPr reader | Record raw selected root only if that actual branch emits it. For descendants reuse the parser's real typed assignments, not tbl_pr_raw_boundary ranks alone. Table extra_xml/revision_xml remain literal unless an existing actual typed child branch proves selected modeled membership. |
| trPr/tcPr | table.rs:1744/:2178 delegate role-specific write_xml_role_in. write_extras_at:215 just copies literal raw payload | Add recorder only to concrete typed event/root branches. Never infer ownership from an extra_xml insertion slot, local name or schema ordering. Source-role methods stay conservative. |
| Conditional regions | styles.rs:2241 parse_conditional_style_properties visits Start direct layer assignments only. Repeated assignments replace the layer. serialize_conditional_table_style:2290 returns all raw bytes for unknown region and unchanged known regions | On unchanged known raw replay, use the same actual selected direct-layer projection with optional physical observation. Do not claim Empty layers were projected by that Start-only parser. On changed output, record actual typed emitted layers. Unknown region remains fully opaque. |

Important correction to r3: preserve unselected/opaque XML relative to the actual conservative provider writer, not by changing what the existing model writer already emits. For example, a changed conditional writer currently removes known projected raw layer children and writes typed layers, while unknown extras replay. F357 records only actual resulting emitted owners. It does not restore or delete additional duplicates to make the recorder easier.

### Concrete shared extraction shape, still unimplemented

Do not add a trait, generic ownership visitor, AST, global side table, model field or public slot enum. For the styles-only helpers, use private concrete functions in styles.rs. An illustrative exact internal seam for the existing group selection is:

```rust
fn selected_style_property_source(
    sources: &[&Vec<u8>],
    local: &[u8],
) -> Result<Option<usize>>;
```

It computes exactly today's qualified LAST selection and nothing else. The existing style_property_bytes and publication recorder are its two actual consumers. This is a proposed function, not an existing callable. A slice-of-slice implementation may instead borrow &[u8] where the real caller can avoid an extra Vec, but must retain identical qualification/error order. Do not allocate a new source inventory merely to satisfy the signature.

For lower property/table parsers, extend the existing private parsing core with optional concrete observation of physical direct modeled-owner spans. Existing entry points continue passing None. Style plan classification uses Some while parsing the actual raw fragment the real emitter is about to replay. The observation is written only on the ACTUAL branch that assigns a typed field or retains the selected carrier. Overwrite the relevant index on later actual assignment, keep first/last flags exactly as existing code dictates, and record coordinates from the actual reader. Empty/Start differences remain those of that parser. Observing a branch cannot validate an input previously accepted as opaque or force a new schema rule.

The existing from_xml_with_property_observation in paragraph_properties.rs:805 and run_properties.rs:1034 observes only ordinary style-reference ranges, not this complete styles publication owner inventory. It cannot be falsely presented as the already implemented generic solution. A new optional concrete observer has to be added to a shared existing private core or a distinct focused observation helper. If that requires traversing/parsing a retained fragment again, its actual parse/projection/work is additional and must be admitted under the chosen domain contract. Do not run CT_RPr::from_xml on a synthetic closed snippet and call it a read of the original bytes.

Reuse actual ppr_modeled_slot/ppr_toggle_slot (paragraph_properties.rs:2601/:2668), existing RPR positions/flags and the existing table is_word_element assignment branches to define projection. A table boundary helper records schema insertion positions, including unknown payload, so it is not a modeled-child selector. Add a concrete known-branch classifier only if both the real parser and recorder call it today. A disconnected new list risks divergence and fails this design.

This extraction must preserve reader trim state, owner namespace bindings, event consumption, duplicate flags, parser errors and scalar fallback. Added observation may collect offsets, not grant Original/current identity. Foreign/unqualified raw children and descendants of unknown regions/extras produce no selected record. For malformed/raw output accepted by the old standalone writer, failed optional observation means exact conservative output, not a new refusal. Valid promised typed owners must have actual positive coverage and may not be silently skipped.

### Scope and proof consequences

Potential product files now explicitly include existing styles.rs, numbering.rs, paragraph_properties.rs, run_properties.rs, properties.rs, table.rs, borders.rs and Native document.rs, only where an actual shared selector/emitter hook proves needed. This is a proposed existing-file inventory, not permission to alter all of them. The representative source phase should first prove whether the existing style merge hooks can cover an owner without a new lower edit. Any actual added file scope and public API difference needs contract/HLD acknowledgement before implementation. No source edit is authorized by this read-only candidate.

Carry all A1-A10 and the original full consumer/mutation matrix. Add precise controls for Start versus Empty conditional layers, flagged toggle carrier versus retained duplicate, public manually constructed position vectors, namespace-qualified start/left and end/right duplicates, unselected raw table slots and an opaque Word-looking nested property. Make recorder-disabled conservative output exactly equal the true provider writer, including failed raw states and current writer errors. Recorder-enabled full output may differ ONLY by the approved deletion ranges. Changing owner selection, conditional admission or source exceptions is a failed control, not a new expected output.

For work, compare growth in actual styles/default/group/selected-leaf counts and independent opaque payload size. Include many siblings, deep qualified modeled parents and long namespace aliases. Track both actual visit/copy counts and peak live buffers, including conservative/reference/append models. A no-op or no-deletion path must not reclassify an actual Source refusal as success, reset sticky state or renew Original roles. A Source/Field allowance cannot be made larger merely because styles work is present. No new allowance coefficient is selected from an observation after it runs.

HLD03 must name the chosen work domain and lifetime, HLD04 must keep Source/Field authority unchanged and define only the narrow selected-root byte exception, HLD10 must preserve existing public style operations, and HLD14 must adopt the explicit B1 exception before approval. If a genuine new public Source operation surface becomes necessary, the plan/API/risk/HLD impact must be revised explicitly before source work. The r3 additive plan API remains proposed, with final SemVer union/F321 pending.

### Closure status at this phase end

B1 and B3 are adopted draft directions, still without product proof. B2 is now factually bounded: no existing general styles admission bridge exists in the inspected entry points, and exact selector reuse must respect assignment/carrier/replay/order distinctions. The recommended smallest direction is a style-domain execution contract inside the proposed plan, while existing Source/Field meters retain their exact owners. That direction requires explicit INT adoption and concrete checked backend proof. If same-ledger Source admission remains mandatory, this proposal is blocked pending a real new selected-styles-input design. There is no invented callable or disabled meter closure.

No prototype, RED/GREEN, mutant, allocation test, copy profile, sample/harness run or source/provider composition was performed. B4 exact additional sample effects and every final rider remain due. This is an actionable mechanism/extraction recommendation with precise hard blockers, not an approved design or a successful contract review. This author must not independently review F357.


### Revision4 decision IDs

| Stable ID | Recommendation and acceptance consequence | Status |
|---|---|---|
| Q-F357-1 | Explicit selected-root producer namespace exception, unchanged other bytes and conservative forms | INT-adopted draft direction only |
| Q-F357-3 | Conservative classification, suffix-only append normalization and actual reference/reread proof | INT-adopted draft direction only |
| Q-F357-2a | Keep Source/Field domains exact. Prefer a separately specified style-domain execution bound inside the proposed plan. If same-ledger admission is required, stop for a real selected-styles-input design, do not borrow Field or JSON credit | Proposed resource-contract refinement, unapproved and unproved |
| Q-F357-2b | Share actual parser/emitter selection and observation in existing files. Separate typed winner, carrier, duplicate replay and output order. Keep all five property layers/known merges and exact source/error behavior | Proposed private extraction, prototype/approval pending |
| Q-F357-4 | Actual provider/candidate sample effects and independent expected-delta review | Unperformed, baseline49unchanged |


## Revision5, concrete style-domain execution and reservation contract

Normal READ-ONLY design, no Source grant or implementation. INT adopts Q-F357-2a style-domain work as a draft direction only, keeping all Source/Field identities and allowances unchanged. Q-F357-2b shared selectors are still proposals. R3/r4 API shapes and resource phrases below are historical where this revision gives a more precise replacement. Neither this proposal nor checked prose constitutes API/design approval or executed reservation proof.

### What reservation means, and the smallest necessary material amendment

Three distinct things must be recorded truthfully:

1. MEMORY reservation: before a NEW F357-owned Vec/String/hash-table growth, check size arithmetic and call its fallible capacity reservation. Failure means the actual allocation is not attempted and a pending optimization failure is retained. Existing serialize/read library allocations are not made prepaid merely by a caller counter.
2. EXECUTION reservation: before a NEW normalization-specific scan, copy or parse invocation, claim its exact one-shot phase/input occurrence or disjoint span. This establishes the finite recipe. It is neither Source input nor a numerical output allowance. There is no reserve_bytes(amount) interface, constant multiplier or refund/replenishment.
3. Existing Source/Field admission: remains exactly the current owner/operation/physical correspondence rules. Neither kind above grants, increases, resets or substitutes for that permission.

The current CT_Styles::from_xml at styles.rs:1702 and quick-xml attribute decoding expose no caller hook to reserve all their internal Vec/String allocations. Full styles parsing calls namespace closure/capture/projection routines with their current allocation behavior. Therefore a universal claim that every transitive allocation has been checked before a new parse is FALSE with current APIs. A phase counter cannot change that fact.

Recommend the smallest material resource-contract amendment: require fallible pre-growth reservations for all NEW F357-owned plan/map/deletion buffers, exact preclaimed finite execution phases for all NEW invocations/copies/scans, and retain the EXISTING allocation/error behavior of the reused XML reader/decoder/model writer. Record their actual executions and measured memory, but do not call their internal allocations prepaid or globally admitted. No new numerical allowance, Source API, XML validator or fallible general parsing framework is introduced. If INT instead requires universal transitive preallocation admission, this design stays blocked: a genuinely allocator-aware parser/decoder backend would be needed and is outside the current approved provider/API surface. This draft does not silently waive that stronger requirement.

Standard fallible allocation is available through Vec::try_reserve, already used in Native document.rs:24757 and OPC code. Official [Vec reservation documentation](https://doc.rust-lang.org/std/vec/struct.Vec.html#method.try_reserve) describes allocation/capacity failure separately from successful reservation. This is allocator capacity admission, not a product work quota. Preserve amortized growth where it exists rather than try_reserve_exact(1) on every append, which can force repeated payload copying. Record actual capacity changes and moved metadata in the prototype.

### Precise owner and input identities

For direct CT_Styles::to_xml, Rust's &self borrow freezes the actual model during plan construction. Existing public style/default/property fragment calls never create a full plan. The plan's private selected-input occurrence descriptor identifies an actual field/vector position in that borrowed model, its actual retained byte buffer and the specific writer branch. Same-valued models/bytes are not interchangeable input owners. Distinct copied occurrences remain distinct even if their contents match. No raw pointer is dereferenced after its owner goes away.

The returned opaque plan owns the actual conservative emission and recorded selected ranges. After construction, it need not retain the model or expose its address: it never applies facts to another model. Its only optional alternate publication is the exact root-only replacement guarded by conservative prefix/tail equality. The plan is non-Clone/non-Copy, has private fields and is consumed once. Owning that value establishes the publication task's identity without a global ID/history or heap identity token. Moving it does not create another input occurrence or another execution permit.

For Native changed styles, after styles_differ_from_part:32083 succeeds, hold an Arc clone of the exact current authored self.styles for the whole pending publication. The existing code already keeps this authored snapshot for emitted_model. Keep an Arc of the exact relationship-resolved source part when it exists, and the classifier's actual source_model/cache pair. Preserve the existing cache.bytes Arc::ptr_eq guard. An equal unrelated model does not establish a source relationship, and a matching path/name does not establish allocation identity. Replaced part bytes still take the existing mandatory reader, malformed styles still fail there, and typed equality is used only for its existing comparison/append meaning.

The ordinary and template branch use this SAME changed-styles block and these exact Arcs. Do not create a ScopedWordOperation for ordinary saves, a fake frozen Word input for styles, or a new ledger on each parse. No callbacks occur inside styles flush, and candidate self.styles mutation/cache install happen only after the final proof. A mutable acquisition that changes the authored Arc before publication would invalidate this pending task rather than make a new plan from equal bytes. This is a local publication invariant, not a public handle/version API. No generation counter or persistent cache is added.

### Private mechanism and no heap-only cursor

Proposed private StylesPublicationSteps stores:

- The current exclusive phase and one-shot completion flags.
- Actual occurrence IDs and byte ranges for selected model raw records, with local offsets into their actual existing owned buffers.
- Actual emission root ranges and local-to-parent rebases produced by the recorder.
- The first pending optimization failure as a small private enum, with no allocating error message while the legacy writer is still running.

This is an execution recipe, not an input/output credit ledger. It has no remaining_allowance field, scalar/Field origin table, input registration, numeric quota coefficient or renewal path. Phase methods take the exact task input/view, not a caller-reported byte amount. Re-entering a completed phase, overlapping a one-pass span claim or presenting a different buffer is an internal planning failure, not permission to run again. Actual parsers and mutations still perform their old semantic checks.

Replace the r3 heap-shared cursor proposal with a stack Cell<usize> borrowed by a private concrete StylesPublicationOutput and its recorder. The sink owns the already-needed conservative Vec, and updates the cell from that Vec's actual length after a successful write. Nested temporary merge writers have their own stack cell/local records, then rebase records when their real bytes are copied/moved. No Rc/Arc allocation is needed just to observe an offset. No trait/generic type parameter or public cursor is added. Existing generic property writers remain generic as today, with an optional concrete recorder through the shared private bodies only where actually needed.

The new sink must preserve the current conservative Vec writer behavior. It does not turn baseline writer bytes into new Source input, and cannot duplicate an entire element merely to measure its size. Metadata reservation failures disable further metadata collection while preserving the first pending failure, but the conservative writer must continue its original work/error path. A valid output is never silently published with incomplete records: a successful legacy path later surfaces that pending failure. The implementation is still unperformed.

### Exact reservations at each NEW allocating owner

| New task | Identity/extent and check before work | Reservation/failure behavior |
|---|---|---|
| Selected input or emission record | The actual current model occurrence/branch. Physical start/end must be checked and inside the actual writer/input buffer | Vec::try_reserve(1) before pushing. Check slot-count/byte arithmetic. No source XML clone per record. Store pending allocation/overflow failure rather than early return that hides an old writer error. |
| Local-to-parent record transfer | Actual temporary output being appended, exact parent start plus each local range | Checked_add and containment first, then reserve destination slots. Each record moves/rebases once, no nested copy of descendant record vectors. No repeated record funding from copied output. |
| Namespace scope map insertion | One declared prefix on an actual recorded ancestor/root opening | Borrow raw names/values where the existing decoder allows, fallibly reserve a new hash entry before insertion and an undo-frame slot before push. Decode each needed declaration once. Decoder-owned allocations remain under the explicit material amendment, not falsely prepaid. |
| Undo frame and namespace state | Exact enter/exit boundary of the actual ordered emitted owner tree | Reserve only for declarations that actually change the map. Restore previous values on exit. Do not clone the entire inherited namespace vector at every level. Frame order/containment must be checked. |
| Deletion record | Exact qualified selected-root attribute/key/value/delimiter/separator bounds | Check containment, sorted order and nonoverlap, then Vec::try_reserve(1) before push. No copy of the attribute or surrounding tag is needed. Lexical ambiguity retains bytes rather than creating parser refusal. |
| Any F357-owned decoded/escaped scratch | Actual lexical input slice and exact needed length from a nonallocating length computation, where available | checked_add/mul before try_reserve and write. No allocating format/to_owned call before reservation. Where an existing decoder owns the allocation, classify it honestly under the material amendment and record it. |
| Namespace omission compaction | The selected owned Vec and its complete disjoint deletion list | Check total removed length and every source/destination interval before copy_within. Length only shrinks. No new payload Vec or grow reservation is needed. One forward copy pass, then truncate. |
| Append assembly | Actual current source Arc, qualified insertion and generated suffix, with conservative length proof | Recheck arithmetic/ranges, reserve the one-shot copy phase, use the existing in-place copy_within/copy_from_slice/truncate. No extra capacity, padding, payload clone or width change. |
| NEW model read or writer proof invocation | Exact owned selected/reference/append Vec view and its named one-shot phase | Claim the phase before calling the SAME existing reader/writer. Call once for that exact byte identity. This bounds the invocation, not its internal allocator. No synthetic wrapper or authored-model substitute. |

Vec/hash capacity is memory capacity, not demand credit. Derived conservative/normalized output supplies the actual byte slice to the next finite phase, NEVER additional Original/current/Field allowance or another pool of permitted copies. The algorithm may not enlarge its recipe or repeat a phase because a generated Vec is longer, an assertion failed, or a copy was just performed. Checked counters record actual bytes/records/passes and fail on overflow. There is no magic coefficient chosen after a test.

Use a private allocation/overflow failure representation and convert to existing OxmlError at the specified propagation point. A recoverable new plan allocation failure must be Err, not a best-effort skip on valid modeled roots. Do not use allocation of a long formatted String as a prerequisite to recording an out-of-memory failure. The proposed error carrier is OxmlError::Io(std::io::ErrorKind::OutOfMemory.into()) for reservation failure, subject to pinned-toolchain proof. Official [io::Error documentation](https://doc.rust-lang.org/std/io/struct.Error.html#method.new) distinguishes heap-allocating custom payload construction from ErrorKind conversion without payload or allocation. No error-format String is needed to retain the pending enum. [ErrorKind documentation](https://doc.rust-lang.org/std/io/enum.ErrorKind.html#variant.OutOfMemory) marks OutOfMemory stable since1.54, below MSRV1.93. This is not a claim that every global allocator failure is recoverable. Exact error kind/text for new infrastructure failures needs prototype/API review, without changing established document-invalid errors.

### Minimum public API amendment for truthful first-error ordering

R3 proposed Result<(Vec<u8>, Vec<Range<usize>>)> from into_namespace_plan. That shape drops the selected buffer on a new planning Err. Native could no longer run its old mandatory conservative read/classifier, so a new metadata failure could hide the preexisting document error. The consuming lifetime improvement is retained, but recommend this exact replacement signature:

```rust
impl StylesPublicationPlan {
    pub fn conservative_xml(&self) -> &[u8];
    pub fn into_namespace_plan(
        self,
        publication: Option<Vec<u8>>,
    ) -> (Vec<u8>, Result<Vec<std::ops::Range<usize>>>);
}
```

CT_Styles::full_publication_plan(&self) -> Result<StylesPublicationPlan> remains proposed. The outer Result there covers the existing conservative writer errors. New recorder-only failures remain private pending state, so the writer completes and its old failure wins. None still moves the original Vec. Some still owns actual Native root-replayed bytes and requires exact root-only prefix/tail/delta qualification. The selected Vec is returned unchanged even if omission planning failed. Old full bytes and selection-only metadata are released before caller parsing, as far as actual comparison permits. No new public Source method, lifetime generic, stage-error enum or work-credit type is proposed.

Two actual consumers justify the changed seam. Low-level to_xml has no mandatory final parser today: after the original writer succeeds, it propagates the omission-planning Result and compacts successful ranges. Do NOT add full CT_Styles::from_xml there or validate previously accepted raw writer output. Native runs its original root replay, conservative read, old serializability semantics and append classifier on the returned unchanged buffer FIRST, then propagates pending optimization errors before any normalization/install. An old writer error wins over root error, root error wins over mandatory conservative parse error, and each original stage retains its relative order. This is a proposed additive API replacing another UNAPPROVED proposal, not an existing callable or approved API revision.

An old Unserializable cache proof is not the same as a new plan-allocation failure. Native must stop using an undifferentiated new public to_xml().is_ok() to turn a new resource/planning error into a persistent semantic proof. Reuse the two stages internally: failure of the existing conservative writer remains the old Unserializable result. A successful conservative writer plus a pending/new optimization failure must be propagated at its allowed point, not cached as Unserializable or installed as Serializable. Consume that probe's exact namespace plan and compact only on success. Keep its actual writer execution/count, no duplicate extra probe. Discard all provisional parsed/cache state when an optimization failure is later propagated. This is a necessary source/API distinction, not a Source allowance change.

### Finite pass recipe, no numerical allowance

The phase reservation is a checked one-shot right to execute the named task on the exact frozen input/derived byte view. It does not make the view an input to Source work. The following sequence is fixed before execution and does not grow with demand:

| Phase | Existing or NEW | Maximum invocation per current publication and preservation obligation |
|---|---|---|
| Cache/source classifier | Existing | Existing styles_differ_from_part, including its cache/source read/proof behavior. No plan created if it decides unchanged. |
| Conservative actual writer | Existing writer, NEW recording | One publication writer, with actual branch/offset records. Existing property merge/capture passes retain their old count/role. |
| Native root replay | Existing, Native only | One existing replay, current escaping/error behavior. A present source is its actual retained Arc, not a same-name guessed part. |
| Root/body qualification and scope planning | NEW | One exact prefix/tail comparison, one ordered opening-tag/scope pass and one deletion-list construction. No opaque descendant cleanup or whole subtree rescans per owner. |
| Conservative model read and serializability probe | Existing, Native only | Once as currently required. Plan-only failures stay separate from semantic writer failure. Full byte view is the actual conservative final-root buffer. |
| Append classifier | Existing | Once before any deletion, unchanged current count/root/model/source/length tests and current F343 behavior. |
| Full branch with no deletion | Existing result reused | No new final parse/proof. Use the actual already read conservative model/proof. |
| Full branch with deletion | NEW | One compacting byte pass, one actual final model read, one actual serializability probe, no second full reference or package staging buffer. |
| Append with no suffix deletion | Existing | Reuse actual conservative reference model/proof, assemble the current append in place and actually reread it once as today. |
| Append with suffix deletion | NEW reference plus existing append | Compact suffix-contained deletions once, one actual suffix-normalized full reference read/probe, assemble append in place, one actual append reread. Equality permits carrying the reference proof, without another append writer probe. |
| Commit | Existing | Only after actual reads/equality/accepted planning results, install package/cache/model. Failure installs none. |

Old source/parsed-model proof attempts can still have their original internal reads/writes. The table counts phase invocations, not a false total of all recursive parser calls. Any reuse must pin the exact byte identity/result it reuses. F357's additional reference/final model read is an actual read with existing parser behavior, not a permission token or counters-only proof.

### Linear passes and dictionary qualification

Let I be actual retained model source bytes visited at selected input occurrences, H the sum of physically examined eligible/ancestor opening headers, R actual recorded roots and D examined declarations. These measure execution inputs/operations, not allowance. Recorder work is one event/record observation at each existing emitter decision, local rebasing once, and no new capture clone. Optional source-owner observation must piggyback the existing actual parser/merge decision wherever it already runs. For a current raw shortcut with no such decision, perform one qualified observation of that exact raw occurrence, skip unknown subtrees and carry its descendant observations upward. Never invoke a full property parser separately for each overlapping ancestor slice.

The NEW XML work is finite linear passes through these actual views: selected input observation, ordered output opening tags, exact root body comparison and final compaction. Hash-map insertion/lookup/undo count is bounded by examined declarations and selected namespace attributes, with no full-map cloning. Expected dictionary behavior is not a proved worst-case wall-clock bound. Do not claim unconditional O(N) time for hashing, escaping, the existing complete writer or the existing namespace-closure parser. In particular existing parser closure materializations can depend on real inherited namespace context. F357 must not advertise a new bound for those unchanged routines just because invocation count is fixed.

The prototype must show each nested input observation is disjoint or piggybacked, not merely report an aggregate visit counter of1at entry. Actual prefix/URI bytes hashed/decoded, frame changes, copied payload, allocation attempts/capacity and emitted record count need their own real counters. Independent growth axes are selected sibling style count, defaults groups, property children, namespace declaration length/depth and unrelated opaque payload. If extra visits/copies become quadratic, revise the implementation rather than grant a quadratic budget or silently decline valid normalization. No time/RSS result or coefficient is claimed in this read-only phase.

### Peak lifetimes and exact model/cache proof

- During construction: the frozen authored model/current inputs, existing conservative output Vec and NEW metadata. The cursor cell is stack-owned. Existing temporary merge buffers live only for their actual existing computation and record transfer.
- During Native root replay: the plan's original Vec and the actual root-replayed Vec coexist, as the original helper already allocated a replacement. No third conservative clone. Compute exact root-delta/omission plan, consume/drop original bytes and selection-only records before model growth when possible.
- During conservative parse/proof/classification: one selected Vec, actual current source/model Arcs and real parsed model. Pending omission ranges/failure are operation-local. Temporary probe Vec/plan is released after actual proof, no retained serialization history.
- After classification: drop the conservative parsed model if a distinct normalized reference will replace it and no other use remains. For no deletion reuse it instead of inventing a parse.
- Full changed bytes: the same Vec compacts, then one actual final model/proof becomes cache. Authored emitted_model remains only under its existing semantics and is not a genuine parse.
- Append: suffix-only-normalized full reference model and actual append reread coexist for equality. The payload Vec is reused in place, length shrinks. On success reread becomes self.styles/parsed, emitted_model=None, reference/provisional model released. On failure all prospective state is discarded.

The existing source Arc and parsed source model may remain live because existing append comparison needs them. Arc clones are sharing, not new XML copies or parser executions. All newly live allocations must be observed and reserved at their actual owning F357 allocation. Existing parser/writer inner allocations remain the explicit material-contract limitation. No saved style/source or model-address cache is introduced.

### Preserved errors, refusals and accepted raw states

Best-effort lexical qualification means no omission for an unproved/malformed raw owner, not success after an allocation/phase violation. A valid selected modeled root is required to produce its complete applicable omission plan or an explicit new optimization failure. It cannot be silently dropped from the promised matrix.

Existing malformed XML/attribute, foreign fixed w/r, stale cache/source, invalid modeled value, unsavable source, root-escape and graph failures keep their original stage/kind. No extra global Source refusal check is inserted before styles work merely to manufacture stronger first-error behavior. Existing Source/Field sticky/foreign/generated checks stay at their actual existing callers. Style work cannot clear them or produce a receipt that makes a later Word writer succeed. A failed style normalization never publishes package/cache/model, never retries with a larger allowance and never treats a generated buffer as Original input.

NEW checked allocation/internal phase failures are explicit behavior for added optimization work, not previously observed document-invalid failures. Their error mapping, combination priority and rollback need actual injected-failure tests. Standard process-wide allocation aborts are not claimed recoverable. No raw-admission narrowing or schema cleanup is authorized.

### Prototype obligations and necessary contract decisions

Q-F357-2a is adopted only as style-domain direction. This revision recommends two exact subordinate material amendments for INT decision:

- Q-F357-2a-M1: reservation covers NEW F357-owned buffers plus one-shot exact execution tasks. Reused XML reader/decoder/writer allocations retain existing behavior, with actual measurements. Do not describe them as universally prepaid. If universal allocation admission remains mandatory, block for a real allocator-aware backend design.
- Q-F357-2a-M2: change the UNAPPROVED consuming API to return the selected Vec and a separate planning Result. Defer optimization failures past the original Native conservative read/proof/classifier. Distinguish semantic Unserializable from a new planning/resource failure in Native proof construction. No public Source method or new stage enum.

Both are concrete proposed contract/API refinements, NOT approval supplied by this author. All current Source identities/allowances are unchanged. The finite recipe is fixed without a numerical allowance. Shared selectors remain proposed, no closure from reading them.

Future authorized proof must inject record/map/deletion reservation failure before each growth, duplicate-phase/different-input/overlapping-span misuse, temporary rebase overflow and first-error combinations with old writer/root/read failures. Assert no partial install and no sticky-role change. Observe true owner/selector coverage, actual reference/append equality and all actual private/API consumer paths on current F342 composition. Verify no-deletion/no-op paths add no new final read and no conservative plan is retained across model growth. R5 adds no execution credit to prior tables.

HLD03/HLD04 must describe the exact reservation versus execution distinction and preserve Source/Field permission, HLD10 saved-byte/public behavior stays bounded, and HLD14 selected-root exception remains a draft amendment. Additional low-level public surface and error behavior go through independent API/contract review and final SemVer union/F321. B4 samples, source/backend instrumentation and every final rider remain unperformed. This normal phase ends at its explicit handoff. The designer must not independently review F357.


### Explicit failure and fallback table

| Condition | Required path, without changing earlier existing errors |
|---|---|
| New recorder allocation/overflow failure during a later-failing old writer | Save first private optimization failure, stop all NEW metadata allocations, continue the exact existing conservative writer. Return its actual old writer error if it fails. No partial successful plan escapes. |
| New recorder failure, writer succeeds, Native old root/read/classifier fails | Keep the full conservative/root-replayed Vec through the separate planning Result. Run each old required stage in its previous order, return the first actual old error. Do not discard its bytes first. |
| Old mandatory stages succeed but any new record/map/deletion/phase reservation fails | Return the pending/new optimization error before mutation/cache install. No silent no-normalization success and no retry with more credit. |
| Well-proved valid selected root with no redundant same-prefix/URI attribute | Successful zero omissions is the correct result, not an error or failure to normalize. No extra final read if bytes did not change. |
| Existing unsafe/unproved/malformed raw replay that the standalone writer accepts | Retain its exact bytes without a new XML validity error. This does not waive positive proof on admitted valid modeled roots. Native retains its original mandatory parser/refusal. |
| Supplied optional publication does not have the exact root-only shape | The public helper may return unchanged supplied bytes with no omissions under its documented conservative boundary. In the actual Native root-only replay path, an unexpected body mismatch is a failed internal proof and blocks claimed normalization. It must be surfaced or diagnosed, not silently called a valid-root pass. No new Source authority follows either way. |
| Existing Field/Source sticky or foreign/generated refusal | Leave its actual existing stage/error intact. Never clear it, register replacement input or use a style execution task as a successful Word receipt. |
| New normalized-final/reference parser or equality failure after the old stages pass | Return that actual error/atomic equality refusal, install nothing. Do not restore a larger output-as-input budget or re-pin wrong model state. |

The failure-deferral mechanism itself must be instrumented and tested. No implementation of a pending-error path exists in this phase, and no assertion above establishes it by inspection. It is the exact proposed error contract needed before source work can be approved.

## INT revision3 draft disposition

The INT fully read revision3 and HANDOVERd24a377a. Adopt B1 as the recommended exact selected-root namespace-attribute exception and B3 as the proposed conservative-first, suffix-only append mechanism. This replaces generated-origin inference as the draft direction. The proposed opaque public plan API remains a proposal until its two actual consumers, shared selectors and real operation/backend admission are proven. No Source phase or implementation approval is granted here. B2 actual selector/backend accounting and B4 exact samples remain HARD blockers. A separate read-only continuation investigates them before any prototype authorization. All proposed execution and API/output obligations stay pending.

## INT revision5 draft disposition

The INT fully read r4 HANDOVER3cb50c22 and amendment5adc8619, then r5 HANDOVERcf2ca471 and complete amendmentaaf15e8e. The full revision chain is authenticated against unchanged r3 and exact appended r4/r5 bodies. Draft custody15files manifestd4c41b17 is retained. B1 selected-root exception is already explicit in current HLD14 and B3 remains the adopted conservative-first/suffix-only direction.

Adopt Q-F357-2a-M1 as the recommended resource contract: pre-growth reservations for all NEW plan-owned buffers, exact one-shot execution tasks, and truthful existing allocation behavior for reused reader/decoder/writer internals. No universal transitive-prepayment claim, numerical allowance, Source/Field authority or output-as-input credit. Adopt M2 as the proposed replacement of the unapproved consuming API: retain the selected Vec alongside the separate planning Result, defer recorder-only failures while the exact old writer continues, preserve Native mandatory root/read/proof/classifier order, and never cache a planning failure as semantic Unserializable. Both concrete consumers and every pending-error path must still be demonstrated. This is draft mechanism adoption, no public API or implementation approval.

Actual shared selector/recorder integration, allocation/phase failure injection, measured visits/copies/peak lifetimes, actual F342-composed publication/error/Source proof and B4 sample effects remain HARD unproved gates. Plan stays draft. No Source phase is granted. A representative prototype must be separately authorized after the actual provider and writer-resource preflight, and independently reviewed before any design approval or formal claim. All named final riders remain pending.

## Current canonical applicability and complete proof consumers

This is a normal INT draft refinement after revision5, not independent review, Source authorization or design approval. Current canonical input is clean619728600bc169b350ef4660d36afe6e0cb6c24f before this metadata edit. Actual F342 Source0b24731d and its genuine LOCAL provider checkpoint7d43e84e are integrated and done. F343 and F363 are also genuine LOCAL complete, with their final riders retained. Historical r3/r4/r5 source pins above remain historical. Current styles.rs is still ce49b505, while lower text77b779b1, paragraph properties66decbf9, Native3adf3458 and Fielda90eaa01 include later integrated providers. Never replace those whole files from an old draft.

Root fully read the488line revision5 and actual custody/private handovers. Normal read-only packet `/private/tmp/s961-f357-current-readiness-1`, manifest394be60127b85e95ed503c5b93c9b09b03ab2e7df90baa473f70fbd5b80fd491, pins current source and its actual unchanged/changed relationship to r5. It supplies no prototype or runtime result.

The M2 proof-consumer inventory includes all FOUR current Native `parsed.to_xml().is_ok()` producers. Fresh document construction at document.rs:27662, package/reusing open at:30162, cache-miss style classification at:32280 and changed styles publication at:32435 must distinguish old conservative writer failure from new recorder/planning failure. The first two are affected consumers even though they do not publish changed styles at those exact call sites. No optimization allocation failure may be cached as semantic Unserializable. Shared model values, old proof counts and successful package open do not settle this.

The proposed `full_publication_plan` outer Result already covers only the existing conservative writer result, with recorder-only failures retained inside the opaque plan. A proof-only consumer can inspect that existing writer success without invoking namespace planning or normalization. This is the smallest recommended use of the two-stage proposed API, without a third public method. Exact pending-state lifetime, unnecessary metadata work, call counts and injected error precedence still require execution. Actual publication must propagate its pending optimization failure at the previously specified stage. Ignoring pending state for a conservative semantic proof is not permission to publish an incompletely normalized valid selected root.

Actual fresh Word-compatible package construction at document.rs:9543 calls full styles `to_xml().expect(...)` before the fresh cache proof. Preserve that existing infallible public constructor boundary. The proposal does not invent a fallible constructor or silently classify its new planning error as a valid model. Any new checked infrastructure failure reaches the existing expectation boundary after its old writer stage. Actual injection must disclose the panic/error and absence of a returned partial document. This is a draft consequence of the existing infallible consumer, not a claim that all allocation failures are recoverable or an approved new API.

Rich-fragment pruning at field.rs:7193 uses a retained full CT_Styles writer to discover numbering references. Rich-fragment publication at:7591 writes the full styles part directly. Both consume the full low-level policy. Their selected-numbering values, actual original callback/input records, Source/error behavior and final part bytes need concrete affected controls. They are not conservative CT_Style or CT_DocDefaults fragment-writer exemptions. No Source/Field credit follows from the normalization plan or derived output.

The concrete sink recipe must also cover actual cursor-bypassing Vec writes. Current full styles writer at styles.rs:1815 directly extends its Vec for root extras, and existing temporary defaults/merge paths contain further direct extensions. A Write cursor cannot observe those mutations merely because it implements Write. Route or explicitly synchronize every actual affected output mutation while preserving exact old bytes, error order and opaque ownership. Do not record raw descendants just because their transport passed through the sink. No second serializer, new recorder trait or whole-buffer clone is authorized.

Current actual FIRST scalar versus LAST qualified property selection remains unchanged. F342-composed pPr behavior and F343 physical BOM append geometry must survive the later representative prototype. The next tests-first scope should distinguish selected roots from earlier duplicates and opaque/foreign descendants, lower full versus conservative fragment publication, actual parent prefix/URI binding, Native full versus suffix-only append, all four semantic proof producers and fresh/rich-fragment consumers. Desired assertions and actual source/build/artifact/semantic outcomes must be preserved before production fixes.

B2 actual recorder/shared selectors/backend accounting and B4 actual additional leaf deltas remain HARD unproved. All A1-A10, fifteen mutants, independent contract/API review, formal current claim, HLD impact and final Source/Word/binding/hash49/CI/SemVer/F286/risk/verification/delivery obligations remain due. Plan stays draft. No Source phase, provider completion or final acceptance is inferred from this consumer correction.

## Draft refinement6, current prototype scope and shared QName policy

Actual product2 has lower and Native compiler0 and one targeted aggregatePASS each. Its selected property witness covers lower w omission/q required binding and Native actual final-root w/q omission. Scalar tests5 subsequently produce actual name/hidden/uiPriority selected-FIRST RED with opaque peers exact, then product6 records all11actual unchanged scalar emitter calls and passes the three targeted aggregates. This covers three scalar rows, not every kind/state. Existing selector helpers and direct fragment writers remain unchanged. Defaults, five property layers, known conditional regions and their selected projected children remain unimplemented HARD B2 gates.

Actual tests7 inject private pending state and reveal four lost-error outcomes on Some empty/invalid-root rebases. Product8 moves the pending check before that optional declination and passes all4targeted aggregates, including all9buffer/error cases. Exact selected Vec pointer and bytes survive. This is private transport discrimination, not actual allocator/one-shot phase injection or a fresh Native consumer execution at the later lower source. Preserve test3compilefailure and test4wronggenericexpected-anchor history with their honest classifications. No blanket green or formal gate is supplied by these prototypes.

Q-F357-2b-N1 adopts a draft recommendation to share the existing format-neutral QName lexical rule instead of retaining the prototype's copied NCName productions. Proposed exact additive public function in existing oxml-core::xml is `pub fn validate_xml_qname(name: &[u8]) -> std::result::Result<Option<&[u8]>, XmlLexicalError>`. This promotes the existing private function without changing its body or semantics. Existing strict XML lexical validation and the actual styles opening-tag qualifier are its two concrete consumers. It returns a borrowed prefix for qualified names and None for unqualified names. It does not resolve a namespace, validate a complete document, grant Source authority or change invalid-raw writer admission. Existing error construction retains the truthful backend allocation domain. No trait, generic parameter, module, file or dependency edge is added.

The planned styles caller obtains the prefix through this validator and the borrowed local segment from the actual QName. Remove all three copied NCName functions. Namespace declaration/value/reserved-binding and expanded-attribute checks still belong to the actual scoped style planner. Prove invalid UTF-8, empty/extra-colon/non-ASCII names and attribute/element qualification through the shared function, with existing strict lexical consumers unchanged. This is a proposed API in a normal design prototype, not API or plan approval. HLD03/shared lexical ownership, HLD10/additive low-level API and final three-host SemVer union must include it if independently approved. The writer-only plan API remains unapproved too.

M1/M2 retain their adopted draft meanings and all original error priorities. Any discarded duplicate raw observation must be justified by the exact disjoint actual-output task schedule, not called universally prepaid. Actual backend/phase work, failure injection, complete selectors, Native full/append/cache/error modes, exact49sample leaf differences,15mutants, independent contract/API review, formal current claim, HLD/scoped/microscope and every final Source/Word/binding/CI/SemVer/F286/risk/fullverification/review/delivery obligation remain pending. No baseline re-recording or public Source API is selected.

## Bounded scalar observation prototype scope

Independent child-projection triage9b95c9b8 identifies two known fixture-premise errors and no new shipping defect. Actual tests21 now reaches four final omission RED groups with all22fixtures admitted, all18earlier passes retained and no masked premise. Run b uses the actual style-header conversion. keepNext projects only qualified Empty. contextualSpacing uses its actual listed-toggle assignment and carrier rules. Nonempty and clear conservative-provider behavior is observational and grants no child membership.

The INT authorizes the next bounded design prototype in existing styles.rs, numbering.rs, paragraph_properties.rs and run_properties.rs, with properties.rs only if the concrete shared observation data must live there. This is not approval, claim or complete B2. Private optional reader/emitter observations must run beside actual successful assignments and final typed emission, including after positioned raw and retained attributes. Preserve existing public and ordinary observation signatures through the existing policy core. No new public API, generic parameter, writer trait, parser pass, payload clone, namespace cleaner or Source authority.

Source read positions describe the exact reader input. Root-closure or final-output coordinates require a checked actual transport proof before publication. The captured and namespace-closed pBdr buffer has no proved unchanged-edge mapping to its original replay bytes. That route stays HARD pending, without guessed rebasing or an extra descendant pass. Changed/inserted border merge output may observe its actual selected container and last semantic physical edge indices in the existing write pass. All22current vectors and prior scalar/default/root evidence remain mandatory and unchanged.

The prototype may close the selected scalar witnesses and changed border slice only. All other selected children, table/family states, unchanged border mapping, backend/work/reservation/task/error closure, current Native/full-append-cache consumers, sample deltas, mutants, public API review, independent complete contract and final riders remain due. All metadata failures stay deferred through the existing recorder and the old conservative writer runs in its original order. No Root record alone qualifies a descendant.

## Selected scalar alias oracle clarification

Actual product22 qualifies the selected q scalar. The remaining alias delta is omission of a redundant f namespace declaration on the qualified q:pPr or q:rPr group root, whose actual w:style parent already binds f. B1 already permits any namespace attribute on that qualified root when the actual immediate parent supplies exactly the same prefix and decoded URI. It is not limited to Word bindings. The two alias expected vectors incorrectly retained the group-root xmlns:f despite that proved condition. The first oracle correction mistakenly searched the scalar root. The immutable lexical vectors identify the actual group and parent, without changing the namespace contract. INT retains the existing B1 contract and requires correcting only that oracle boundary, with exact lexical ranges and ancestor binding premises. No namespace declaration on an unselected duplicate, foreign root or opaque descendant becomes eligible.

The next bounded transport correction removes the two new single-instantiation generic forwarding wrappers. Bind the existing concrete StylesPublicationOutput cursor and actual positions inside concrete style writer entrypoints, preserving the existing generic policy core and public/ordinary signatures. No new public API, writer trait or payload allocation is selected. Add equal-parent, different-parent and same-URI/different-prefix controls for the newly exercised non-Word declaration. Required rebindings remain exact. Original product22 failures and all conservative/fragment vectors stay preserved as evidence. Border ownership/mapping, full B2 and all remaining gates are unchanged and pending.

## Bounded unchanged border correspondence prototype

INT adopts readiness25 manifestbc45ed10 as the next design prototype, not contract approval or implemented authority. Existing styles.rs, numbering.rs, paragraph_properties.rs and borders.rs may carry fixed operation-local successful-parser selection ordinals through the actual unchanged pPr branch into the already scheduled complete emitted-style observation. Resolve actual final physical spans anchored to the selected pPr owner. Prove the actual capture and root-closure chain preserves direct element order in its known reader mode. Never rebase captured byte coordinates, add a payload walk or infer selected child ownership from names, model equality or a boolean alone. Ordinary/public and Source-role callers keep their exact old behavior and no certificate. New metadata is private, checked and failure-deferred behind original parser/writer errors. No Core change, new public API, generic wrapper, trait, file or module.

First close only unchanged and q-alias border replay. Retain all23 tests24 vectors, expected byte ranges and all existing scalar/context/non-Word controls. Changed/insert border rows stay HARD RED pending their separate actual typed-emitter and last-semantic-winner proof. Add one grouped existing-module correspondence control for lexical capture differences, direct foreign peers, opaque descendants, Start/Empty physical aliases, last-assignment semantics and reader-mode/failure declination. Preserve exact old conservative bytes and semantic outcomes before checking new final spans. One selected lower build/list/run plus the same8 controls, own existing target and frozen-input receipts. No opportunistic repair or widening on a failed premise.

This is a bounded draft experiment only. Full border, remaining child/family/table/conditional states, complete B2 and work/reservation/task/error/backend proof, current Native/full/append/cache consumers, sample/hash49, mutants, independent complete contract, public API review and every final rider remain pending. Existing observation invocation counts and resource behavior require actual qualification before any formal approval.

## Bounded changed border emitter prototype

Tests27 manifest e5e7c1a authenticates59files, actual compiler0/list24/23PASS1historical border FINALRED. Four new actual full CT_Styles inputs admit the existing whole pPr comparison and prove selected container/last-edge ordinals, final physical spans/parents and exact output equality. Expanded reader mode and two old-error controls pass. All23historical functions and18full four-way byte vectors stay exact. This closes only that prospective unchanged domain. Product26's inherited-f premise failure remains preserved and mixed-f historical cases have no admitted unchanged proof.

INT authorizes the next bounded existing-file prototype in styles.rs, numbering.rs, paragraph_properties.rs and borders.rs using readiness25's actual typed-emitter and existing last-semantic-merge route. Record successful real CT_PBdr/edge emissions, require actual emitted QName/namespace to match the typed semantic slot, and carry fixed private provenance through existing source snapshots/merge loops. Public edge source_xml can name a mismatched or foreign root. Some(edge) or an existing selected boolean alone is no proof. Preserve that old writer behavior while declining unsupported provenance. Both actual typed supplied proof and actual LAST semantic physical index are required before selecting a changed/inserted edge. Earlier aliases, duplicates and opaque descendants retain their old byte/update policy and gain no membership by name alone.

Use actual output element ordinals and existing final-style observation for final spans, never captured-offset guesses, another payload walk, copied eligibility maps, a generic forwarding wrapper, new public API or Source permission. Keep None clear distinct from Some(default) and actual empty typed emission. Preserve original source/parser/writer error order with checked fixed metadata and the existing deferred fallible recorder. Source-role/ordinary callers retain exact defaults and behavior. Existing writer selection and complete retained-model equality are unchanged.

Retain all24current controls and their known expected vectors. Add a bounded grouped control for actual typed insertion, current empty/clear, selected aliases/duplicates and unproved public foreign/mismatched retained source, comparing old conservative bytes and error outcomes separately from new omission. All B1-qualified same-prefix/same-decoded-URI declarations follow the existing contract, including non-Word prefixes. Unexpected extra deltas must be preserved and explained, never avoided by constraining production to an incomplete oracle or changing expectations during the run. One selected lower compiler/list/run and the same8existing controls, frozen Source and own exclusive target. No automatic repair or wider family/API/backend work.

This remains a draft experiment with complete border success unperformed. Full B2, other selected children/families/defaults/tables/conditions, backend work/copy/reservation/task/allocator/phase/first-error proof, current Native/full/append/cache consumers, sample49, fifteen mutants, independent complete contract/API and every final rider remain due.

## Border alias oracle and remaining transport-error proof

Product28 manifestda45aca9 authenticates76files, actual compiler0/list25/24PASS1alias FINALRED. New8typed/merge controls and prior7correspondence controls pass. Historical unchanged/changed/insert/clear/unprojected border rows pass. Independent inspection of recorded complete XML proves the ONLY alias discrepancy is one xmlns:f declaration plus separator on the already qualified Word q:pPr GROUP ROOT, whose actual immediate Word style parent binds f to the identical decoded URI. The actual source-group membership was already proved, with no unselected/opaque/foreign deletion. All18old conservative/fragment/expected vectors stayed exact during that run.

INT adopts the same B1 ANY-namespace contract already used for the two scalar-group alias corrections. Correct only this third alias expected group-root f omission, using independent expected/conservative lexical ranges and actual parent-binding premises. Keep every other vector and every production byte exact. One guarded lower compiler/list25/run plus the same8controls may qualify that TESTS-ONLY correction, preserving product28 and its failing oracle honestly. This is not a hash baseline or changed namespace policy.

Product28 also preserves an unexecuted B2 transport-error concern: closed_root can invalidate actual_supplied while output currently propagates original supplied.invalid. Prepare a separate concrete failure-disposition recipe through the actual existing helper/transport branch, with original writer errors retained, before any product correction or error-closure claim. A fabricated invalid flag or impossible producer premise must not be called allocation failure. The next test-only phase grants no propagation fix. Full metadata failure/backend/work/reservation/task/phase proof and all broader B2/current Native/family/sample/mutant/API/final obligations remain pending.

## Actual corrected border corpus checkpoint

INT read the complete tests29 handover8765c5f2 and authenticated all60 manifest members c69975cc. Actual compiler0, zero diagnostics, list25 and25PASS0FAIL on preserved artifactf49e286f. Same8existing controls each pass. The one test-callsite inverse restores all product28 bytes. All production/other5017 inputs and every other test/vector remain exact. All18actual/conservative/fragment buffers match product28,17expected buffers match, and only the proved border alias group f declaration plus separator is removed from the last expected buffer. No namespace contract, baseline or output changed.

All8typed/merge and7prospective correspondence rows retain PASS. This proves only the bounded prototype corpus. The closed_root transport-invalid propagation concern remains unexecuted/unfixed pending a separately adopted real-branch error recipe. Complete metadata failure/backend/work/reservation/task/phase/lifetime/family/current Native/sample/mutant/API/independent/final closure remains HARD pending. No formal approval, claim, genuine LOCAL or complete B2 follows from25passing aggregates.

## Defensive closed-root transport discriminator

INT read complete readiness30 handover623a9b03 and recipe, authenticated manifestc6ef9bda, and adopts a bounded TESTS-ONLY existing styles module discriminator. Create two real PPr/border producer outputs and correctly paired positive metadata first. Then deliberately cross their actual private producer packets so the real closed_root span/suffix guard reports Coordinates invalidity. Require actual old writer bytes preserved and desired returned invalid propagation. Do not set invalid=true manually, invent OOM, change current model/equality or claim this private pairing misuse is admitted public input. No correctly paired public reachability to newly invalid metadata has been proved.

Add actual ordinary-versus-observed original-error controls. Prove early and proposed later parser stages before claiming their priority, and preserve an earlier rejection as helper-boundary coverage rather than a full publication claim. All new rows collect their own premise/outcome before the final aggregate, so the intended propagation RED cannot hide the other controls. The same25old functions/vectors and8existing controls remain exact. One guarded lower compiler/list/run follows Source freeze. This grant includes no product propagation fix, new allocation hook, Source credit or broad failure campaign. After a real compiled discriminator Root may authorize the smallest separately scoped correction. Full B2/allocator/backend/current Native/family/sample/mutant/API/final obligations remain pending.

## Minimal adjusted-invalid propagation correction

INT read complete tests31 handover7b44c776 and authenticated59members manifest0b192344. Actual compiler0/list26, old25PASS and one new grouped semanticFAIL. Two actual typed producer packets have qualified paired closure. Deliberately crossed private metadata hits the real closed_root whole-span guard with adjusted invalid=true, while the merge returns invalid=false and exact old bytes. Matched positive and early/late identical original errors pass, all4rows execute, old8controls pass and all18four-way vectors remain exact. This is a genuine defensive private Coordinates discriminator, not a public/OOM finding.

Authorize only the existing source-merge output flag wiring to retain actual_supplied.invalid alongside original/already-recorded invalid state. No early return, unproved-policy change, new parse, allocation hook, public API, selection, namespace omission, writer bytes or error priority change. Keep every26existing test/vector and all other production files exact. Freeze Source and run one guarded lower compiler/list26/run plus the same8controls, preserving the failed producer evidence. Any unrelated failure or wider fix returns to INT. Complete B2/public reachability/allocator/backend/work/family/current Native/sample/mutant/API/final proof remains pending.

## Actual adjusted-invalid checkpoint and defaults tests scope

INT read the complete product32 handovera1d6f146 and authenticated all58members manifest19853b19. Actual compiler0 with zero diagnostics, list26 and26PASS0FAIL on immutable artifact055dc22f, plus the same8existing controls each pass. Every old vector and all producer/paired/error observations remain exact. Only the intentionally crossed private packet now returns its actual adjusted invalid flag. The one-expression inverse restores tests31 source and all26test bodies. Correctly paired public failure reachability, allocator/backend payment and complete B2 remain unproved.

Read-only current-family readiness identifies the next bounded TESTS-ONLY slice: selected bold under docDefaults/rPrDefault/rPr. Existing StylesPublicationRecorder::defaults records five roots but no selected bold child. Existing default parsing and conservative property writers are real callable producers. Use current CT_Styles::from_xml, full_publication_plan and to_xml plus conservative CT_DocDefaults::to_xml. Do not use a missing proposed helper as RED.

In existing styles.rs tests only, first qualify complete parsed-model equality, actual LAST qualified wrapper/property and selected bold behavior, physical spans and immediate parent bindings. Collect independent rows for unchanged defaults, changed bold, fresh typed defaults, insertion into empty property or missing wrapper, clear bold and selected property, aliases/duplicates/foreign/opaque peers and required/equal/rebound prefixes. Preserve earlier raw survivors and actual conservative selection. Compare complete conservative/fragment/full-publication bytes and parsed values before asserting exact declaration/separator omission membership. An ordinary parser/whole-model premise failure is not the desired semantic RED. Each row records its own premises and outcome so one failure cannot hide the rest.

All26existing functions,18four-way vectors, typed8/correspondence7 and defensive4 observations remain exact. No production/lower-file/public API/parser/selector/allocator change or new module/file is granted by this tests scope. Use the same physical private tree and exclusive target sequentially. Freeze Source before one guarded lower compiler/list/run and the same8controls. Retain actual compile/artifact/member/outcome receipts, failed premises and all old evidence. A real discriminator returns to INT before any separately scoped product repair. Other leaves/families, backend/reservations/work/copies/phase/lifetime, current Native full/append/cache/proof consumers, samples49, fifteen mutants, independent API/contract review, formal claim and every final rider remain pending. Plan stays draft.

## Defaults-family observation correction scope

INT read complete tests33 handovera1a0bea9 and authenticated60members manifeste9d3c1ca. Actual compiler0/zero diagnostics/list27/child101, old26PASS and one new aggregateFAIL. Every13row passes its actual complete-model/LAST-wrapper-property/physical-parent/conservative-output/preservation premises. Eleven rows expose missing selected bold record0versus1, nine also have independently proved byte differences. Fresh and missing-wrapper insertion already have correct bytes but lack the required membership record. Both clear controls pass and must keep unselected raw survivors unrecorded. All18old vectors, typed8/correspondence7/defensive4 observations and8old controls remain exact. No expected output is repinned.

Authorize the bounded production observation extension in existing styles.rs only. Extend private StylesDefaultsPositions with the existing concrete scalar-position metadata for selected default run-property bold. Observe beside actual successful default parser assignment, resetting it when an actual later qualified wrapper/property replaces that owner. Existing conservative selection, equality, wrapper shape and raw preservation remain unchanged. Use the already existing CT_RPr observed writer for actual generated default properties. Thread and check those facts through existing defaults wrapper/property merges and actual local-to-parent appends, then register the selected bold child under the actual recorded rPr parent. Fresh, unchanged, changed and insertion paths must each consume their real emitter/parser facts. Clear/remove paths supply no child record. Retain original writer error priority and first pending metadata failure.

No public API, lower-file change, extra XML pass, payload clone, new selector policy, generic forwarding helper, allocation hook or early failure is selected. Preserve all27test bodies, every expected/actual old vector, other5017inputs and all ordinary conservative bytes/errors. Freeze Source before one guarded lower compiler/list27/run and the same8controls, with exact restoration/applicability receipts. Any unrelated failure returns to INT without autorepair or repin. Complete family coverage, backend reservations/work/phase/lifetime, current Native consumers, samples49, fifteen mutants, independent/API/formal/final qualification remain hard pending. This is a bounded design prototype, plan stays draft and no LOCAL claim is made.

### Defaults correction mechanical test reconciliation

The private existing from_source_xml_in may take the concrete extended observation carrier directly. Adapt only the existing tests33 call/setup mechanically, preserving its fixtures/assertions and an exact inverse, rather than adding a new parser-core forwarding function for a private test signature. Existing ordinary from_source_xml remains its existing wrapper. Fresh observed defaults may use one actual temporary rPr emission through the existing concrete sink and a real append, without a second serialization, clone or parser. That temporary/copy cost remains explicitly unqualified backend debt.

Before Cargo the author identified the inherited defaults12 fresh test's exact five-total root assertion. Adding the now-required bold child necessarily makes six records and shifts later indices. INT authorizes this one metadata-oracle reconciliation: independently identify the same five original named physical roots, assert all original spans/parent links, and assert exactly one added bold child under the selected rPr, total6. Preserve original fixture, conservative/full bytes and zero-omission assertions. Keep the complete before-image/diff/inverse. No blanket minimum count, skipped old root, opaque promotion, actual-derived expected omission or other test repin is selected. Tests33 retains all substantive assertions. The original failed/missing-record evidence stays immutable. This is the existing draft's expanded selected-child obligation, not a new shipping defect or accepted byte delta.

## Actual defaults-family checkpoint

INT read complete product34 handover333cdd8a and authenticated66members manifest4c69b293. Actual compiler0/zero diagnostics/list27/27PASS and all8old controls pass on immutable artifactd26da543. Every13defaults row reaches its desired final assertions. Eleven selected bold owners each have exactly1record at the independent physical span under the actual rPr, while both clears retain0. All original models/conservative/fragment/expected buffers remain exact tests33. Nine actual outputs now match the unchanged expected deletion output, the other4actual buffers remain exact. Recorded independent expanded XML trees agree before/after. No byte fixture or namespace contract is repinned.

All18earlier vectors, typed8/correspondence7/defensive4 remain exact. The ONLY test adaptations are the separately approved mechanical private-carrier call and original-five-roots plus new-bold exact-total6 reconciliation. Their complete inverse restores the whole prior27test suffix. Existing styles source is d270d9cd, other5017inputs exact, full catalog1753cf8c. A fresh observed default rPr uses an actual temporary plus append, explicitly retained as backend cost, not free work. Source/Cargo/target/evidence holds end. Full B2, other property/table/conditional families, allocation and execution reservations/work/copies/phase/lifetime, current Native full/append/cache/proof consumers, samples49,15mutants, API/independent/formal and final qualification remain hard pending. No complete B2, approval, claim or LOCAL follows these passing aggregates.

## INT backend readiness35 and lower-only observation scope

INT read the complete readiness35 handover661fdf49 and recipe0e326376, authenticated all3members manifest ea36d2e9, and retains the existing draft M1/M2 directions. The recipe corrects the proof inventory to four legacy boolean sites versus six current prototype calls, three outside flush and three within it. Fresh initial styles publication at the existing expect is distinct from the later proof-only cache initializer. Proposed proof-only conservative success and publication planning-error transport need separate independent API/error review. The proposed infallible-constructor planning-error panic consequence is explicit, with no returned Document::new error, silent conservative publication fallback or API approval inferred from this note. Current Native7395 and Core5e71 differ from the old private producer. Any later current-prefix port must use guarded owned hunks, never an old complete Native file.

The next bounded design-prototype phase is LOWER ONLY tests and inert instrumentation in the existing private styles.rs. Execute readiness35 L1-L4: actual owned try_reserve requests/capacities/growth, deterministic real capacity-overflow failures at those exact owners, first pending failure and continued old writer/error behavior, actual raw/namespace/attribute/rebase/compaction visits and logical byte-copy extents, plus the newly added fresh outer rPr temporary discriminator. Preserve the distinction between that new outer buffer and existing inner positioned-raw work. Counters record actual operations with checked arithmetic. Observer storage is test overhead. No entry constant, capacity change or pointer reuse becomes a claim about complete transitive allocator work or hardware copies.

Preserve all27 original lower functions and every original18vector, typed8, correspondence7, defensive4 and defaults13 expectation. Each inert instrumentation edit needs an exact inverse recovering the entire current d270 styles file, and every other5017input must remain exact. Existing private Native3642, lower RPr/PPr/borders/text/Core/Field, production decisions, public signatures, Source authority, quotas and known output fixtures are outside this Source grant. Do not add a backend phase gate, pending-error fix, visibility change, direct-writer refactor or new product file/module. Real capacity-overflow injection is neither actual OOM nor a proved public path. Cross-crate Native Result/expect transport and proof counts N1-N3 remain separately unexecuted and ungranted, with no public fault hook added to connect test configurations.

After Source freezes, use one batched lower existing-lib compiler and positively listed independent bounded groups on the same exclusive private tree/target. Run the original applicable27functions and8controls with the new observations once, preserving every actual failure and premise boundary. A new-temp desired-zero assertion may legitimately fail. Return sealed complete evidence before any product correction. No Native build, current-prefix port, HLD/status/commit, complete B2, API approval, formal claim or final acceptance is supplied. Actual Native/rich consumers, remaining families, finite backend implementation, error-order/lifetime proof,15mutants and all final riders remain hard pending.

## Actual lower observation36 checkpoint

INT read complete observation36 handoverccdb8af1 and authenticated87members manifest2b90208c. Actual compiler0/zero diagnostics and immutable artifact035da8bd have30positive members. INT independently verifies all22waited commands, exact5018pre/post guards and no timeout. The ten actual owner-capacity-overflow rows and work6rows pass, original27functions and8controls pass independently. All original vectors/test bodies remain exact. Entire33-edit instrumentation inverse recoversd270, current styles7e455303 and other5017inputs remain exact. No Native or product repair ran.

The fresh outer rPr temporary test reaches its final desired-zero assertion and fails101 with actual1. Before failure, old conservative bytes, selected bold membership/actual rPr parent, zero omissions and observed creation/release premises pass. The added outer buffer appends21bytes and has capacity32. Existing inner positioned-raw scratch remains a separate unmeasured cost. This is a genuine owned prototype discriminator, not a new canonical product finding. No actual OOM/public fault reachability or complete B2 follows the ten deterministic real capacity-overflow errors.

Observed raw/header/attribute/decode-input/rebase/compaction/copy operations have checked counters. Lexical extents do not establish decoded URI Cow ownership, library hash traversal, physical allocator copies, full destructor/lifetime behavior or universal allocation admission. Finite production phase enforcement, actual Native transport/proofs/current-prefix port, remaining selected families, API/error review,15mutants/B4/strict/formal/final remain hard pending. A separately authorized narrow existing-core visibility/direct-observation phase may remove only the added fresh outer buffer after exact scope adoption. It is not granted by this checkpoint, and Native continues to require its own separately qualified work.

## INT narrow fresh-defaults direct-emission prototype scope

INT adopts the separately confirmed two-file prototype remedy for observation36's genuine new-outer-temporary failure. A later explicit Source grant may change only existing styles.rs and run_properties.rs. In the latter, make the existing write_xml_role_core crate-visible without changing its signature, body or generic parameters. In the fresh defaults rPr branch, construct the existing concrete StyleScalarEmission with the actual publication recorder cursor, call that same core once with its existing observed arguments, and remove only the added outer temporary and append. Observer-disabled fragment emission stays unchanged. No new wrapper, serializer, cursor, public API or source permission is introduced.

The real outer cursor produces absolute child spans. Keep the rPr parent property calculation at base plus its relative0..actual_length, but register these absolute children with scalar_children base0 ONLY in this fresh branch. Retained and merged paths keep their existing relative-coordinate bases. Do not double-add the parent base or manufacture a local cursor disconnected from actual writes. Existing inner positioned-raw RPr scratch and its writer body remain exact and are not claimed absent.

The owned NEW observation36 test's physical-path premises need an explicit mechanical reconciliation: new outer temporary creation/release0/0, append bytes0 and temporary capacity0, plus one successful direct emission observed at the actual completed core call. Preserve its desired temporary-count0 assertion, actual conservative/full bytes, exactly one selected bold root, independent actual rPr parent/physical spans and zero omissions. Every original27function/vector, typed/correspondence/defensive/defaults corpus and8controls stays unchanged. Preserve the entire prior RED packet and record this small owned-observer assertion adaptation rather than claim unchanged physical instrumentation.

Freeze Source before one lower existing-lib build and rerun the affected30functions/8controls, exact original bytes/ownership/old-error/reservation transport and new zero-temp/direct-emission observations. No Native edit/build, current-prefix port, finite production phase gate, new resource policy, owner-family broadening, API approval, HLD/status/commit/formal or final acceptance belongs to this narrow phase. All backend/Native/family/B4/15mutant/independent/final obligations remain pending. This scope adoption is not an automatic Source continuation. Root must separately grant an available writer slot after existing review ownership ends.

## INT actual direct-emission product37 and next family tests39

INT read complete product37 handoverc19719a5, authenticated all89manifest memberscf43a799, actual immutable artifact8bff2aa3 and all22waited zero-exit source-guarded commands. One lower compiler0 has zero diagnostics. Positive30membership, three backend groups, original27functions and8controls pass. The fresh outer buffer RED is now GREEN with creation/release/append/capacity0 and one actual completed direct rPr emission. Conservative bytes363 and original parent/child/one-bold/zero-omission assertions remain. Existing inner positioned scratch is unchanged and unclaimed0. The complete two-file inverse recovers observation36. No Native, current-prefix port, universal allocation, full B2 or final acceptance follows.

INT also read complete readiness38 handoverd872a6cd and recipe5b96b42a, authenticated all3manifest members8cc8821b, and adopts only its bounded three-aggregate TESTS-FIRST styles.rs slice. Preserve product37 production and all30functions/8controls exactly. Actual parser assignment, conservative output and independently derived physical parent/ranges precede each desired membership. Cover known conditional firstRow/lastRow pPr keepNext/contextualSpacing and rPr bold, paragraph defaults with actual LAST wrappers/property and a distinct run-default peer, and bounded base/conditional tblW/trHeight/tcW plus tblBorders seams. Include changed/clear/missing/duplicate/alias/foreign controls. Unsupported ingress is an explicit premise limitation, not semantic RED. Existing Start-only conditional parsing means a final Empty layer does not replace an earlier Start layer. Do not change that premise to force a desired selection. These are representative seam tests, not every inventory member or complete table/default/conditional acceptance.

Correct two readiness38 factual errors without altering its sealed evidence. Canonical27662 is fresh parsed-cache proof,30162 ordinary/reusing open,32280 cache miss and32435 conservative publication. Three proof-only sites may discard pending metadata after actual old writer success. The three publication proof sites must transport pending metadata failures before installation after old-stage precedence. NEW planning failure can remain INSIDE an Ok plan, so six is_ok calls do not universally conflate it with old semantic writer Err. No broad replacement, API/error approval or Native edit is granted.

When INT explicitly grants Source capacity, append only the three grouped tests in existing styles.rs test module in the same physical tree and exclusive target. Preserve every other5017input, all prior immutable packets and a complete inverse to current e8184fec styles. No production, table.rs, Native/Core, instrumentation permission, new file/module/API, field authority, expectation repin or repair. Freeze Source before one batched existing lower lib compiler. Positively list new and affected old membership, run independent bounded groups, preserve each premise/semantic result and all30plus8controls. Use escalated process supervision from its first launch. Stop after sealed evidence and return all holds. A compiler or fixture problem requires a separate narrow correction grant. Full inventory, finite phases, backend/error/current Native/Source/rich routes,15mutants, independent complete review, formal lifecycle and every final rider remain pending.

## INT tests39 setup failure and narrow retry40

INT read complete tests39 handover4afba4b7 and authenticated all19members97342702. One compiler101 E0308 precedes every row, listing, artifact and runtime. The shared tuple borrowed base OptionBoxCT_TcPr as a box reference versus conditional direct CT_TcPr reference. This is test setup failure, not model admission, missing carrier or semantic RED. Entire failed packet and all previous product37evidence remain immutable.

INT separately grants only one extra as_ref on that BASE tuple member, retaining every other test/fixture/assertion/expected/production byte and5017inputs. Exact inverse must recover full5871f295styles. Retry40 stays in the same physical tree and exclusive target, freezes Source before one lower compiler, and runs only originally authorized three groups plus all30old functions/8controls after positive membership. Preserve actual independent premise/semantic outcomes, source/artifact/wait receipts and all limits. Return sealed40evidence and all holds with no automatic further correction. No production/API/Native/current-prefix port, broader scope, B2, formal or final acceptance follows.

## INT authenticated tests40 and readonly remediation readiness41

INT read complete tests40 handovere663adc2 and authenticated all82manifest members3371567b, actual immutable artifact8ced24b2 and22source-guarded waited commands. One compiler0 has zero diagnostics and positive33membership. Three new groups exit101, old30functions and8controls pass. All35row records reach desired-membership-and-omissions after recorded parser/conservative premises. Conditional12of16, paragraph defaults6of7 and table7of12 fail with nonempty missing child indices and no wrong-parent indices. Ten rows reach both membership and byte equality. The25failing rows stop before their later byte equality assertion, so their logged buffers are not byte-assertion success.

The one extra base-cell borrowing conversion exactly reverses to failed39, every other5017input/production/old30body stays exact, and prior39all19/product37all89 evidence remains immutable. Complete packets39and40 are durably copied and independently verified. These are remaining existing-draft transport defects, not new shipping findings or API absence. Foreign base label means qualified base plus foreign opaque peer, not foreign table-layer admission. Missing table layers are zero-owner controls, not insertion proof. No finalEmpty parser or expected-vector correction occurred.

INT grants READONLY readiness41 only, no product/Cargo/target/runtime/port. Map actual12conditional/6defaults/7table RED rows to real final-emitter and metadata-loss sites. Propose smallest concrete styles-only conditional and paragraph-default child transport first using existing scalar/border emitters, checked owner/buffer coordinates and pending failure transport. Separately bound real table optional-observer scope rather than infer child ownership from roots or local names. Preserve selected Start-only layers, LAST defaults, unknown/opaque/rebinding/earlier raw exclusions, actual fresh absolute0 child rule, first-old-error precedence and all35desired assertions. Inventory exact callers, new-owned reservation arithmetic and lifetimes before proposing a product phase. No new public API/generic/payload walk or Source authority is selected. Return a sealed recipe before any Source grant. Full family/backend/phase/Native/API/15mutants/formal/final obligations remain due.

## INT readiness41 adoption and bounded styles product42

INT read complete readiness41 handover7182367a and recipe2ca94888, with all35row mappings and four-member manifestd272e3d2 authenticated. Adopt only the proposed first styles-only product slice for12conditional and6source-backed paragraph-default missing scalar facts. Seven table rows intentionally remain RED. This is an isolated design prototype, not formal approval, all-family B2, public API or final acceptance. No claim of future GREEN. A separate Source grant is required.

Only existing styles.rs may change. Replace private six-root conditional output by concrete four-field StylesConditionalPositions carrying same roots, separate paragraph/run fixed child positions and first pending failure. Observe actual successful LAST Start-layer assignments in the SAME existing comparison parse, with no repeated parse or broader Empty/unknown-region admission. Child positions refer to captured bytes: prove actual captured bytes equal the actual original span or existing exact opening-closure/suffix correspondence before checked rebasing. Failed correspondence remains pending Coordinates and returns its actual unclosed branch to INT. No guessed offset, transcript API, payload walk or altered parser source. Generated conditional path uses the SINGLE existing output buffer with actual cursor and existing observed pPr/rPr emitters, no extra layer buffer/copy/emission. Register children under the real returned layer parent and add only actual conditional append base. Clears and each conditional vector occurrence retain independent facts.

Extend PRIVATE defaults positions with paragraph_children, retaining run_children and its fresh absolute0 branch exactly. Explicitly permit the one unavoidable old tests33 private carrier-literal default field adaptation ONLY, fixtures/assertions/vectors unchanged. Extend existing checked mover/replayed-wrapper transport for actual run slot1 versus paragraph slot3. Actual LAST wrapper/property assignment and reset own each field, foreign/earlier raw stay unselected, decoder error precedence unchanged. Source-backed paragraph generation replaces its ALREADY existing WriterVec sink with StylesPublicationOutput and existing write_style_observed, same one emission and empty-property fallback. Existing merge helper selects actual supplied/old carrier, closes root and checks suffix correspondence. retain adjusted invalid state. Register pPr child under actual pPr parent with outer defaults base exactly once.

No fresh sourceNone paragraph path, pPr core visibility, table.rs, conditional/default border eligibility, new API/generic/trait/file/module, Source permission, quota or semantic selection change. scalar_children is not border registration. Existing old payload buffers/backend allocation are not prepaid or removed by observing them. New fixed numeric fields add no heap descriptors, all metadata growth uses existing checked fallible owner paths, first pending new error waits behind original writer/parser completion. Preserve actual parent ranges, raw payload, unknown namespace shadows, direct fragments and full conservative output except independently eligible declaration deletion. No hidden heap record clone, speculative writer or extra parse.

Before Source, preserve current386f0e41 plus all5018inputs and immutable40/39/37 evidence. Add bounded existing-module correspondence/transport guards if necessary, with independent actual physical premises and no weakened original35expected vectors. Keep original30test bodies/vectors and8controls exact except the single acknowledged private literal field. Freeze Source before ONE batched lower build, positive listing, three original groups plus old30/8controls and any explicit new guards. Every repaired row must reach BOTH child membership and full expected-byte assertions. Seven table REDs and any failed capture correspondence stay honestly unclosed. Preserve full inverse/owned-diff/catalog/config/artifact/identity/wait/row outcomes and return all holds. Compiler/premise/old-control/new-output failures require a new grant before any repair. No automatically launched mutation campaign. final15mutants and all family/backend/Native/API/formal/final obligations remain due.

## INT actual product42 and header tests44 scope

INT read full product42 handoverd4fb21e7 and authenticated all88membersc78fed6d. One compiler0/zero diagnostics/list33/artifact22192583 and22waited source-guarded commands yield actual35row totals26bothPASS,2conditional FINALbyteRED,7table membershipRED. All18targeted membership checks pass but only16targeted rows reach both success assertions. Defaults7PASS and conditional14PASS, old30and8controlsPASS. Source9c875bc6 has a complete23hunk inverse to386f0e41 and only the explicitly allowed oldtests33 private literal adaptation. No allGREEN, fullB2 or current canonical shipping result is claimed.

The two reached byte failures retain xmlns:w on changed contextualSpacing with f:slot but no actual emitted local/ancestor f binding. Exact header/ancestor proofcb503c77 is metadata-only namespace analysis, not a traced guard or full schema claim. Existing header predicate and consuming normalizer statically decline missing attribute scope. Current supplied typed facts alone do not close that separate eligibility premise. Preserve original35fixtures/assertions/vectors, both actual FINALREDs and complete42packet, with no automatic oracle or product correction.

INT read complete readiness43 handover93935c85/recipee7e91f79 and authenticated3members1f1f211c. Approve only ONE separately named tests44 aggregate in existing styles.rs with four independent rows, firstRow/lastRow times original-unbound versus local-bound-f partner. The positive fixture adds only local xmlns:f on the selected original contextualSpacing BEFORE actual parse and the same typed changed path. Assert actual retained emitted binding through the existing raw carrier, actual conditional/pPr/child owner and independently derived exact conservative bytes, physical parent/ranges and expanded attribute scope. A missing carrier/binding premise is a failed setup, not new semantic RED or permission to add a ghost ancestor binding.

New unbound negative proves exact selected header and declaration preservation while independently accounting for omissions on other eligible roots. New bound positive keeps required localf/f:slot and removes only independently redundant localw plus its separator, with full exact output. Resolve actual emitted element AND every attribute scope using a separate namespace stack, check duplicate expanded attributes and actual local/ancestor bindings. Earlier input scope is not emitted scope. Keep direct actual-header predicate observation separate from ONE actual consuming full-plan path, with original plan/bytes retained before consumption and no extra serializer just to create counts. An additional to_xml call is explicitly a separate consumer.

Explicitly allow default-inert cfgtest observations at actual missing-attribute-prefix return and successful header completion, using existing fixed backend work slots30/31 ONLY after searching every actual use/zero assertion. Filter the synthetic contextualSpacing/f:slot target, with no product decision, default behavior, public hook, fault, Source credit, pointer authority or production payload walk. Separate direct and consuming-path observer scopes. Counters must measure actual reached guard decisions, never test entry. If filtering requires a reusable product hook or unreliable identity, omit it and keep that causal path unverified. Exact instrumentation/test removal must recover complete9c875bc6, all old35/30/8 bodies/vectors and other5017inputs. No production policy or assertion repin.

Only after an explicit Source grant, preserve42/40/39/37, freeze before ONE existing lower build, positive34membership, new4rowaggregate plus original3groups/old30/8controls. Original twoFINALRED and7tableRED remain expected campaign failures and must be reported honestly. A passing new aggregate is not original35GREEN or API/B2/formal acceptance. Return sealed actual scope/branch/membership/full-byte/compiler/artifact/wait evidence and all holds. No correction or next product phase is authorized automatically. INT will adjudicate any original fixture-premise reconciliation only after actual new runtime and separate review while preserving permanent unbound-header protection. Every table/freshdefault/border/family/backend/phase/Native/API/15mutant/final obligation remains pending.

## Actual tests45 and proposed conditional fixture-premise reconciliation

INT read full45handover4a199853 and authenticated87membersf3f03ede plus23source-guarded waited commands. Failed44compiler E0277 supplied no runtime. The separately granted45retry only maps the new private error through its existing conversion, no Debug derive or expectation/fixture/counter change. Actual compiler0/zero diagnostics/artifact640ebd3d/list34 and all4new causal rows PASS. In separate actual direct and once-consuming scopes, original-unbound partners measure missing1/success0 and preserve the exact header. Actual locally bound partners measure missing0/success1 and retain required localf/f:slot while omitting precisely redundant localw ranges352..423or351..422. Full independent byte assertions pass. Original35OUTPUT observations remain BYTEIDENTICAL42, including the same2FINALREDs and7tableREDs. Old30and8controls pass. No original test is yet corrected and no allGREEN is inferred.

Propose a separately reviewed fixture-premise reconciliation, not a product repair or weakened normalizer. The original changed firstRow/lastRow inputs admit typed scalar facts but their generated header loses the earlier f ancestor. They therefore fail the existing emitted-attribute-scope eligibility premise before optional declaration deletion. The new causal experiment proves that specific old preservation path and the genuinely qualified partner through the SAME typed edit. Historical42/44/45source/assertions/actual failures stay immutable.

The proposed ONLY change to the original35case construction is adding local xmlns:f=urn:fx357 to selected contextualSpacing BEFORE parsing for changed mode in each of firstRow/lastRow. Preserve every original typed value/edit, f:slot marker, independent physical membership/parent/scope/deletion derivation, expected-output algorithm, full-byte assertion, unknown peer and other33inputs/observations. This creates the actually eligible positive formerly intended by those two rows, without admitting unbound headers or dropping a failure assertion. Keep permanent45original-unbound negatives and bound partners EXACT, including their reached branch counters and required-declaration preservation. No current field/table/freshdefault/border/Source/public policy or production change is proposed.

A different actual agent must audit the full source/evidence and this exact premise reconciliation before INT adopts or grants Source. Confirm that the new local binding survives real carrier emission and is required in its actual scope, and that both former positive rows still require full independent bytes. Refute this recommendation if the new proof does not cover their path. Review of this fixture premise is NOT complete F357 contract/microscope, fullB2 or final acceptance. Any approved later execution must report all original35rows with an explicit two-input delta and actual new results, preserve all previous failures, and leave7tableRED and every remaining obligation named. No Source grant or expectation change follows this proposal alone.

## INT independently reviewed fixture reconciliation adoption

Actual nonauthor fresh360 header-premise report7a7e1ff2 records zero defects, zero smells and zero nitpicks WITHIN this two-input aspect. INT read it fully and authenticates all11review inputs plus actual42/43/44/45packets and the explicit unchanged35output comparison. No confirmation pass is required. This is not full F357 contract closure, implementation microscope, fullB2, current canonical Native or final acceptance.

Adopt ONLY the proposed two-input correction after that actual independent review: local xmlns:f=urn:fx357 on selected contextualSpacing BEFORE parsing for original changed firstRow/lastRow. Every typed value/edit, marker, actual parent/membership/scope check, independent deletion derivation/full-byte assertion, opaque peer and other33inputs stays exact. Permanent45unbound and bound cases and actual direct/consuming guard assertions stay byte-exact. Preserve all original42/44/45source/assertions/failure evidence. No guard, production namespace policy, Source, API, schema or resource behavior changes.

A separate Source grant may apply this fixture-only46phase in existing styles.rs, exact two-input inverse to ee734b45 and other5017exact, one existing lower batch with positive34listing/new4causal/original3groups/old30/8controls and all actual source/artifact/PID/wait receipts. Verify the new two original positives through real carrier/scopes and both assertion stages, without preclaiming them GREEN. Require allother33complete observations byte-identical45 and permanent4causal observations unchanged. Report seven remaining table REDs honestly, with no all-familyGREEN. No other fixture correction or product repair is implicit. Actual results and all holds must return before another phase.

## INT actual46 and bounded table seam tests47

INT read full46handover7e75a6a9 and authenticated89members45788c06. Actual compiler0/zero diagnostics/list34/artifactad949ac1 and23waited source-guarded commands yield conditional16of16/defaults7of7both assertion stages PASS, permanent causal4PASS, old30and8controlsPASS. Original35now28bothPASS7table membershipRED. Both corrected inputs are byte-identical to proved45bound partners with actual emitted localf/ALLattribute/WordQName/parent qualification. Every other33complete original observations and all permanent4case premise/branch/output lines remain byte-identical45. Exact fixture-only inverse recovers ee734b45. This is actual two-fixture reconciliation, not fullB2 or table success.

INT read complete table-readiness1 handovercdd080dc/recipee556a7e6 and authenticated4members329bdb85. Seven current table REDs map to tblW,trHeight,tcW,tblBorders,top only. Important actual parser facts are width/top Empty-only, borders Start-only and trHeight value/rule assignments that can have different physical contributors. Current four-field conditional metadata must not be replaced with an obsolete array-only assumption. Public mutable table_properties_xml cannot use old load facts by typed equality. Existing private border writer has a retained source-root witness inaccessible to two-file code, so no validSome shortcut or permanent blanket omission is approved. These are unimplemented seams, not asserted closure.

Authorize only a separately granted TESTS-FIRST47slice, ONE new aggregate in existing styles.rs test module, with all existing35inputs/expected derivations/permanent4/old30/8and every production/other5017byte exact. Use bounded representative rows for current generated base/conditional five witnesses. retained alias/default namespace and LAST successful Empty widths/top within LAST successful Start borders. started/foreign same-local raw controls. public raw replacement with equal typed values and a newly inserted duplicate winner. trHeight split-value/rule contributors and generated counterpart. None/Some(default) and retainedSome(top) validWord versus foreign/wrongQName. and raw empty/multiple-root/trailing/unbalanced boundaries. Reuse real existing constructors/parsers/writers, no missing future metadata API as RED.

Every row first proves actual current semantic assignments, actual publisher-selected buffer/branch, conservative bytes, physical immediate owner/namespace/QName/ranges and old error/admission. Equality is not Source or physical identity. New desired membership/omission assertions apply only where these criteria establish a single actually selected/supplied owner under existing contract. Split-contributor or other unresolved retained domains remain explicitly observational with current values/output preserved, not manufactured eligibility or fullB2PASS. WrongQName/foreign/raw peers keep their bytes/errors and no qualified child record. Existing7positive REDs stay unchanged. Bound the concrete row manifest before Source freeze, not a Cartesian expansion.

No table.rs/borders.rs production, private visibility, shared-selector extraction, new public API/generic/trait/module/file, extra production payload pass/parse, raw-pointer authority, Source permission or resource change is granted in47. A later retained solution needs actual SAME assignment/conversion rules in the existing scheduled scan, explicit old-error behavior and current public-buffer correspondence, never stale load ordinals or localname scanning. Any third-file visibility-only existing border witness is a separate reviewed proposal. Test-only observations use existing callables and independent physical facts, no new production hook.

After separate Source grant, preserve currentd63f38eb and all prior packets, exact appended-test inverse and full5018guards. Freeze before scoped lower check, and only check0 permits one existing-lib no-run build/list35/newaggregate/original3/permanentcausal4/old30/8controls. A check is not runnable evidence. Preserve actual per-row premises, reached/unreached assertions and expected existing table failures, artifacts/PIDs/bounds/waits, no globalGREEN or automatic repair. Return sealed evidence and all holds. All remaining families/freshparagraph/borders/backend/finitephase/currentNative/API/all15mutants/formal/final obligations remain pending.

## INT authenticated table tests48 and read-only mechanism proposal

INT read the complete tests48 handover417a4d1d and authenticated all94members against manifest107f75b0, the actual executed e9bef04b artifact and all25 source-guarded waited commands. Failed47metadata check101 supplied no runtime. The separately granted48retry changes only the new top.val comparison to ST_Border::Single and two new expected error spellings to the existing lowercase invalid value prefix. Its complete inverse recovers failed47styles3ea6cd4b, with all other5017inputs exact. Actual scopedcheck0, lib build0 with zero diagnostics and positive35membership precede semantic execution.

All23new declared rows execute. Twelve asserting rows pass real model assignment, emitted QName, parent and attribute-scope premises, then fail on exactly five missing child records and no wrong-parent records. Their subsequent full-byte assertions remain unreached. These include generated base/conditional, retained aliases/default namespace, actual last successful Empty width/Start borders/Empty top, started and foreign peers, public raw equal-value replacement with a new physical winner, generated split-height counterpart and valid Word-qualified Some(top).source_xml. Eleven observational or old-policy controls pass without being promoted to eligibility proof. They retain public raw typed mismatch, separate physical height/rule contributors, None/default distinctions, foreign or wrong-QName top sources and actual conservative malformed raw outputs. Empty-element Some(top).source_xml reaches the unchanged direct/full error, invalid value: started border source root missing.

All original35 and permanent causal4 complete observation lines remain byte-identical46. Conditional16/defaults7/causal4/old30and8controls pass. Original table aggregate retains seven missing-membership failures. No all-table, full B2, current Native, API, formal or final success follows. All source and target holds ended, stylesb735b591 remains a private prototype.

The next authorized task is READONLY table-mechanism2 only. Require exact owned hunks and current conditional carrier integration, shared actual assignment/conversion semantics in an already scheduled scan, public raw-buffer correspondence and unchanged first-error policy. No stale load certificate, extra payload walk, localname selector or invented validator. Retained split height remains observational until an exact contributor policy is proved. Any existing private border-witness visibility change must name its precise third-file scope before approval. Explain metadata cardinality and layout costs, preferring bounded active-layer transport over a large certificate attached to every published leaf. These are proposal requirements, not a product or visibility grant. Both Source slots are currently assigned to other features. Every prior family/backend/phase/lifetime/current Native/API/mutation/independent review and final obligation remains pending.


## INT bounded table prototype Source scope

Mechanism3 is adopted only for a private generated-base/conditional and retained-conditional prototype on existing tests48stylesb735, not formal approval. Use one fixed five-range plus invalid carrier in existing table.rs, optional concrete parameters on the existing four reader/writer cores and ordinary None paths. Preserve actual LAST assignments, one-time same-reader origin conversion, existing BOM eligibility, split-height contributor exclusions and old parser/writer error priority. Styles consumes pending coordinate failure only after old success. No retained-base raw redesign or new public API is authorized.

Actual top records require the existing writer witness and first-close whole-span geometry. Capture roots.len before the existing per-style writer and its end before the existing observe_raw_in scan. One filtered monotone cursor scans only that newly added root-index range, with fixed bounded active metadata. Sort actual table child registration physically and place the container before top. Prove nonoverlapping actual top emissions. Earlier styles and later paragraph-border EOF appends are excluded. No event-by-all-roots scan, side heap list, extra parse or guessed local-name eligibility. Earlier closure, trailing/multiple roots or malformed raw remains unqualified with old bytes/errors. Preserve the existing retained-table candidate and paragraph-border replay.

The permitted product scope is existing styles.rs/table.rs, only the pub(crate) visibility token of existing borders.write_xml_observed with exact body/signature, and one mechanical ordinary None argument at revision.rs2145. The last adaptation was discovered before edits and preserved in preflight-only table-fixed1, three members0a2129b8. No Source/Cargo or semantic result arose there. The renewed table-fixed2 grant permits that exact call adaptation, with every other revision byte unchanged and no forwarding wrapper or relocated core.

Preserve every original35/new23 expected vector and permanent header causal control, old30/8 and all other inputs. Freeze Source before one scoped lower check and conditional targeted existing-lib batch on the original exclusive tree/target. Both membership and full independent byte assertions must be reached for each claimed repaired row. Retain all remaining REDs and actual source/artifact/process/wait outcomes. Setup or unexpected semantic failure returns before further repair. No automatic mutations, strict gates, claim, commit or full acceptance follows. Retained-base raw, all families165, backend/finite-phase/allocation/lifetime, current Native/API, fifteen mutations, full independent reviews and all final riders remain due. Plan stays draft.


The bounded signature coupling also permits only an ordinary final None at the existing CT_TcPr test call in text.rs35997, preserving every assertion, fixture and production byte. The prior actual check E0061 and pre-Cargo manifest-envelope failure stay preserved with zero semantic credit. Any further actual ordinary callers of these exact existing observer cores may receive only mechanical None arguments with recorded beforeimages. This exception does not authorize an unrelated text change, new wrapper, feature or expected-value repair. Every old test body remains exact except explicitly recorded ordinary signature-call adaptation. Formal acceptance and plan draft status are unchanged.


## Actual final-frame prototype discriminator and unresolved transport

INT fully read late-frame-tests1/2 handovers and authenticated all8setup and26actual members. Tests-only styles2f9bbfa5 preserves complete table-fixed4 beforeimage1d275cfa and every old35/new23/causal4/old30/eight-control vector. The first broad358versus authenticated357input-count guard and newline inverse check are metadata failures before Cargo, never semantic RED. Corrected metadata-only retry has actual check0/build0/membership0/aggregate101, four waited children, fresh:false9ad7abb7 and no timeout. No Source correction occurred.

All ten rows reach constructor, raw, current-model, root-only Some and physical-owner premises. Four actual captured style-pPr/style-rPr/default-pPr/default-rPr controls pass both None/Some because local r=Relationships closure survives. Four retained-base rows retain known missing child metadata, not a newly qualified unsafe deletion. Two retained conditional rows pass None but fail Some: later inherited r:b or r:rPr becomes Word after only root r changes to Word, yet an earlier unselected w:b loses its local xmlns:w. Actual forty header comparisons are31PASS9FAIL, with seven known missing-base omissions and two late-frame deletions. This is private prototype ownership/verbatim membership failure, not proved text-value corruption, final consumer reparse or a new canonical shipping finding.

Both attempts are immutable in home s961-f357-late-frame-checkpoint1,38members0a5f9d18, all Root authenticated. Final-frame-readiness1 HNDd7bcb2e6/recipea8ce5c3d/three-member manifest03c2618d are fully read and authenticated. The plan currently owns XML/roots/pending only. Its early scan has live typed/replay borrows that a mechanical move to consumption loses. Per-record QName validation cannot cover unrecorded later assigning siblings or layers. Broad Some refusal cannot satisfy equal-value/local-rebind/nonWord positives.

One deliberate additional borrowed final-frame scan is a proposed direction, with real event/namespace work. New per-modeled-group owned value witnesses would require explicit metadata allocation/admission/lifetime/index/error design. A different next read-only study compares borrowing actual current CT_Styles through an explicit unreleased candidate consumer-signature revision, requiring concrete model/physical-owner correspondence under public replacement, reorder and mutation. Neither an independent current-model argument nor matching ordinal proves original ownership. No signature change, owned witness Vec, extra scan implementation or complete mechanism is approved by this record.

Changed-layer correspondence, physical owner indexing, new metadata admission and Native mandatory writer/read/proof/append error ordering remain unresolved. All actual3old/8new retained-base expectations, both conditional failures, full165families/backend/current Native/API/15mutants/strict/independent/formal/final obligations remain binding. This sole plan stays draft. No product Source, Cargo, public API, status, new shipping story, ledger, baseline, push or tag action follows.


## INT bounded original-witness prototype direction

INT fully read and authenticated the three-member borrowed-consumer packetc4b5d6e1 and original-witness packetf5f4d35e, recipes c454dfdc and4e1e68c6. A later borrowed CT_Styles cannot prove production-time ownership after swaps/mutations. Do not add that public parameter, whole-model comparison writer, hidden model clone or new owned value-witness Vec for the next bounded prototype. The existing plan instead represents its immutable production-time XML snapshot. Original qualified ranges may carry finite supplied scalar values only after real producer qualification, not arbitrary equality or Source permission.

For the bounded SAME-proved-parent scalar/retained-base slice, adopt one additional borrowed dual-frame final event scan and explicit original/final coordinate separation. Original values are decoded once per active original slot. Final LAST assignment must use the actual shared ordinary decoder/carrier rule and selected actual parent, with equal/mismatch/local-rebind/nonWord controls. Untagged/unproved slots gain no descendant authority. Adding a small concrete role tag to existing records has real layout/backing cost, to be measured and admitted. No large per-leaf certificate or separate value vector is selected.

Adopt in-place unstable physical ordering only if a prior static/retained-evidence audit proves unique certified original owner starts and exact parent correspondence. Convert actual parent indexes to original starts before sorting, then restore only exact original parent matches with checked containment. This costs O(RlogR) comparisons, not a claimed linear total. Namespace URI/map/undo/depth/header and deletion scratch have real fallible admission and lifetime costs. No hidden index vector, event-by-all-roots search or repeated witness-subtree parse is allowed. A valid same-start producer case blocks this representation and must return to INT before Source changes.

A separately producer-minted complete closed-bold-only RPr tag may cover the actual closed-layer case only when every other typed/raw/carrier/revision field is default/empty and actual emission qualification holds. A new layer requires the same complete ordinary projected shape. One equal bold never certifies arbitrary RPr/PPr or raw-bearing groups. Same-parent scalar retarget and full new-layer promotion remain distinct. Add actual equal/unequal/opaque/extra-field controls without changing the existing ten-row premises or closing inherited prefixes to hide them.

This is a limited normal design-prototype direction, not full story/API/Source authority approval. Existing original3/new8 retained-base membership/byte assertions and both conditional failures remain exact. Before implementation, confirm parent-start uniqueness. Any new owned index representation or broader full-family group schema requires a separate explicit decision. Preserve mandatory old writer/root-retention/read/proof/append error priority and transport new metadata errors only through the existing pending-result seam. Native canonical-r refusal remains distinct from lower Some API cases, with actual noncanonical Native admission still owed. Full165family/backend/current Native/API/15mutants/strict/formal/independent/final obligations remain pending. Story stays draft.


## Actual bounded original-witness prototype results and cost scrutiny

INT fully read pre-source AUDIT6fd2b153 and authenticated three-member manifestd0f7b7cd. Actual20retained root sets/60records have unique starts and exact original parents. Construction trace covers the bounded current registration paths, including defaults12 and four EOFborder27 controls. It is not proof for every unimplemented family or arbitrary fabricated metadata.

Product1HND47823c06/31membersc972eea2 preserve only check101 from three new literal-if spacing tokens and one unused-mut warning. No build/runtime/RED is credited. The initial module-inverse newline check was a separately recorded metadata failure. A four-token/two-line correction with exact whole inverse to718b yields product2styles3172ff18, tableeb1a8d91 and pPr9e170a42. All old tests/fixtures/expected vectors remain exact, with only one new four-row closed-layer aggregate appended.

INT fully read product2HND4e991c94 and authenticated all82membersc049b5d0. Actual check/build0, fresh:false3d8711b9, positive37membership and27guarded commands wait0/no timeout. Seven groups pass, row summaries4closed-layer/10late-frame/23table47/4header44/16conditional39/7defaults39/12table39. Old30and eight controls pass. Former original3/new8retained-base failures reach desired membership/full-byte assertions, and both previous conditional late-frame failures pass unchanged expectations. Observational/old-policy rows are not newly admitted owners. This is bounded actual evidence, not full165family/general-layer acceptance.

Real measured target layout is root56bytes/tag1, scalar slot192, group376 and final frame5496bytes. The implementation owns two namespace maps plus URI/key, undo, depth and deletion storage. No one-map, zero-cost, RSS, timing or complete finite-phase claim follows. Extra final scan and RlogRsorting remain actual added work. New allocation/failure/error-priority and simultaneous lifetime bounds need scrutiny before broadening. No new value/index/model witness vector or borrowed-current API was selected.

Complete failed and fixed packets are copied to new immutable home children, with original and outer SHA/size/mode/mtime independently verified by INT. A fresh nonauthor must audit the actual bounded mechanism and resource structure before the next Source scope. Full B1-B4/165families/backend/current Native/API/15mutants/strict/formal/independent/final obligations remain pending. This sole plan stays draft, with no Source continuation or acceptance of all public paths.


## Independent original-witness pass1 and separate remediation

Actual nonauthor Codex agent /root/contract_362_fresh completed .claude/reviews/F-X357-original-witness-contract-pass-1.md, SHA60f280a9,2defects1smell0nitpicks. INT fully read the report and independently reauthenticated all10248 frozen input hashes. The author corrected only its ancillary cost citation to product2HANDOVER line23 before returning ownership. No review-time Source or runtime mutation occurred.

INT adopts D1, D2 and S1 within this existing prototype story. D1 requires actual successful Start tcW assignment to retire an earlier Empty certificate even when that Start cannot mint child authority. D2 requires ordinary outer LAST docDefaults selection to retire the superseded earlier defaults subtree, without promoting opaque later bytes. Both are static counterexamples awaiting actual retained/public-producer regressions, with None, unchanged/equal and local-rebinding controls. S1 requires compact namespace/geometry depth state and dense semantic slots only for actual owner elements. Preserve dual-frame checks, exact old fixtures/vectors and pending metadata-error priority.

The audit lease has ended. A separate author may prepare a bounded remediation recipe, with tests-first Source authorization only after INT reads that recipe. No full-family/new-layer promotion, API approval, Native acceptance, claim, status, completion or final rider credit follows. All previous165family/backend/15mutant/strict/formal/final debt remains. The sole plan stays draft.


## Actual review remediation RED and active Source phase

INT fully read tests1HANDOVER6cc224f7 and all63membersa8f739e0, independently verified23actual command identities/waits/source/output receipts. D2 reaches16 independent desired full-byte assertions,13PASS3genuineRED. D1 initially has6PASS10full-facade admission failures, zero semanticRED. That failed transport remains immutable, preserved custody66manifest755cbb68 with all hashes/sizes/mode/mtime checked.

INT then fully read tests2HANDOVER ef21486f and all25members8da780cc, verified4actual command identities/waits/source/output receipts. Only D1 test transport changes to existing conditional reader with actual emitted namespace bindings and real Start-observation retirement. All12 lower-plan rows reach premises/fullbytes,10PASS2genuineRED for unequal/equal Word assignment. Four original-rWord cases pass the exact existing facade refusal assertion, without ingress credit. Prior D2 suffix40d4be92, production3172, allold37 and other5017/356 remain exact, so D2 is consumed without replay. Tests2 preserved custody28manifest33d29551, independently authenticated including modes/mtimes.

A separate Stage2 styles-only Source phase is now owned by author334 on the original private357tree/target. D1 successful semantic assignment must retire unqualified earlier child proof, D2 outer LAST defaults must retire its exact old subtree, and S1 compact depth plus concrete actual-owner LIFO storage must replace dense arrays on opaque/scalar frames. Actual emitted styles root and immediate eligible parent are necessary, with no modeled-looking root resurrection inside opaque payload. Exact old37/D1/D2 assertions stay unchanged. New cost/highwater/real reserve-failure/old-error controls are pending. Source must freeze and return before a separately granted Cargo phase. No current production result, clean review or fullstory acceptance is claimed.


## Actual bounded D1/D2/S1 remediation execution

INT fully read source-only product1HANDOVER6e772e79 and all24members1d9b29bb, then executed product2HANDOVER238f5626 and all143membersd0b6f6ad. All31 actual process/source/output/wait receipts independently verified0, no timeout/signal. Scopedcheck0/build0, fresh:false2adae55a, profileopt1/debug2/assertions/overflow true, featuresempty, positive41membership. Only styles0af31b3f changed, allold37/D1/D2 bodies/fixtures/vectors and other5017/356 inputs exact. Source stayed frozen throughout.

D1all16PASS includes12 actual lower-plan rows and4 separately labelled existing facade refusals. D2all16PASS, including the three former outer-defaults failures. Original seven groups retain exact4/10/23/4/16/7/12 row summaries, old30 and8 affected controls pass. Equal Start gains no certificate and equal late defaults gains no promotion. Historical tests1 facade failures and genuine D1two/D2three REDs stay immutable and attributed.

Actual layout frame88, owner2016, slots enum1888, pending112, scalar192/group376/root56 bytes. Six generic/modeled-looking opaque depth0/8/32 rows pass. Actual owners3/high-water3/capacity4 remain constant,8064 owner backing, while compact geometry high-water4/10/34 and capacities4/16/64 grow. Scalar leaf has no dense owner, and nested modeled-looking styles does not resurrect grammar. These are bounded target layout/storage observations, not RSS or full finite-phase acceptance. Four real try_reserve capacity-overflow cases at geometry/owner sites10/11 hit1/2 pass. Actual old mandatory border-writer error precedes these stacks at the admitted call. No environmental OOM or all first-error paths is proved.

All Source/Cargo/target holds ended, target idle. A fresh actual nonauthor must reassess D1/D2/S1 on this frozen mechanism before another Source scope. Full165families/general layers/backend/resources/Native/API/15mutants/strict/formal/independent/final debt remains. This sole draft has no fullstory approval or LOCAL completion.


## Independent pass2 and first-failure design escalation

Actual nonauthor pass2SHA609fd083 reports1defect0smells0nitpicks, retaining D1 and resolving D2/S1 within scope. INT fully read it and independently reauthenticated all10437 frozen hashes. The audit lease ended. A later valid Empty can revive last_eligible after a newly Word invalid numeric Start, although the real CT_TcPr reader returns its first error and never reaches that sibling. This is a static unexecuted continuation, not another actual RED.

INT fully read first-failure readinessHANDOVER48117ac5/RECIPE30ce9343 and authenticated3members70f00bd0. A per-slot failure flag is insufficient: gridSpan or nested border/margin decoding can fail the same reader before a later width. Monotonic qualification must cover the actual affected reader outcome and dependent proof domain, keeping conservative bytes and pending metadata errors without a new public validation failure. Full165 deferral does not waive errors that invalidate an already claimed scalar witness. All current41 test bodies and producer0af remain unchanged.

Before another production attempt, an actual independent design assessment must decide the proof-unit boundary and complete reader-error coverage. The author recommends independently emitted CT_Style/CT_DocDefaults units, with failure propagated through actual dependent readers, while acknowledging whole CT_Styles parsing returns globally. Root requests comparison against a bounded actual semantic-reader pass per disjoint affected unit, if shared complete primitives cannot cover all current witnessed owners without another validator. That alternative has explicit extra scan/model-allocation work and has not been adopted. Existing CT_Style::from_xml_with_prefixes rejects conflicting writer namespaces before its content reader, so using that whole facade under the lower Some rWord tests would repeat the earlier wrong premise. Any private shared-content qualification must preserve the public fixed-prefix guard, old error priority, old positive/opaque vectors and actual allocation costs. No new Source or helper/API is approved by this escalation.


## Adopted first-failure proof-unit decision, 2026-11-16

INT fully read independent first-failure design pass1be8210ae and reauthenticated all10290 pinned inputs. D1 remains open. Adopt its per-emitted CT_Style or CT_DocDefaults qualification unit, with monotonic rejection of that complete recorded subtree after an actual semantic reader error. Independent healthy emitted siblings remain eligible. This does not claim whole CT_Styles reader success or alter Native mandatory validation.

Adopt one actual shared semantic read per disjoint certified unit, retaining the exact encoded namespace context. A private two-purpose CT_Style core must share the actual existing body, preserving ordinary root and conditional fixed-writer guards in their existing positions. Metadata purpose may skip only those policy guards. Defaults reuse the actual existing from_source_xml_in reader. No parallel ten-leaf validator, public API or extra module is selected. Typed semantic errors decline unit authority. Actual nonsemantic allocation or transport errors retain identity through the private pending-result seam. Metadata Coordinates and Allocation are classified at their own boundary. Mandatory writer and Native read/proof/append errors retain precedence.

Added traversal, context, temporary model, raw capture, projection and destruction are real costs. Keep at most one temporary unit model live and drop it before the next unit. No whole-part clone, index catalog, per-leaf parse, quota increase or universally linear work claim follows.

Separate Stage1 tests-only authorization preserves all41 old bodies and vectors on private0af. Author334 has frozen styles1616e572 after appending one aggregate declaring24 risk-based rows. Actual child-reader errors and cursor premises precede complete-byte whole-style expectations. Header and failing-default coverage requiring unavailable APIs stays pending. One scoped check and conditional one existing-lib build/list plus the new aggregate and affected old positives are authorized. Outcomes remain pending. No shared-core extraction or unit-veto wiring is authorized until genuine current-producer RED is sealed and inspected. This sole plan stays draft. All full-family, finite-phase, Native, API, mutant, strict, formal and final obligations persist.


## Qualified first-failure whole-style regressions

INT fully read tests1HANDOVERf3c03300 and authenticated52members97c872bf, eight actual receipts and exact old prefix. Its23strict-sibling and1strict-cursor half-open premise failures reached no desired byte assertion. Preserve this failed run, with custody55manifest6affc068 independently authenticated. The old D2 helper and new aggregate each emitted an unused-field warning at both compiler stages. The original handover's all-new attribution is corrected here without rewriting evidence.

Separate tests-only retry corrects those comparisons and adds physical QName/span premises, preserving all fixture/model/expected membership/full-byte blocks and old41 prefix. INT fully read tests2HANDOVERec0458dd, authenticated53members015d933d, all5018tracked/357compiler inputs, all eight actual process/source/output/wait receipts, executed and preservedb0664b7c and34 dependency hashes. Actual check/build/list42 pass. Four old positive groups pass. No production or core change occurred.

All24 new rows reach their intended complete-unit byte assertion:17full-output equalities pass and7genuine whole-style-verbatim failures remain for Word-qualified invalid width, width then other slot, gridSpan, nested margin, non-top border, RPr size and PPr spacing. Actual existing child/conditional error and cursor premises precede these failures. No fixture-premise failure or absent-API RED is claimed. INT independently parsed all24 already recorded expected/reference/actual XML strings. Healthy defaults and before/after styles, plus every byte outside the bad style, match the independent expectations in all24. In the7failures, expected bad-unit bytes equal selected reference while actual bytes differ. The later final whole-part Rust assertion remains unreached in those7, distinct from this read-only log comparison.

Source134ca786 is frozen and all execution holds returned. The new aggregate warning is resolved by real QName use, with the old unchanged D2 warning retained. Next is read-only mechanical shared-core extraction readiness before any production Source grant. Unit-veto wiring is a separate later decision. Header and failing-default semantic-purpose coverage, all full-family/resource/Native/API/mutant/strict/formal/independent and final obligations remain pending. Sole plan stays draft and D1 remains open.


## Shared semantic core and archived predecessor classification

INT fully read source1HANDOVERd3768736 and both patches, authenticated16membersec097da2 and all5018tracked/357compiler inputs. Independent reconstruction of all6mechanical hunks recovers the original sole parser body and ordinary calls. Only3ordinary callers select FixedPublication and only2existing guard pairs are gated. All old42 bodies,24vectors, guard/context/namespace-plan helpers remain exact. New19direct rows are separate from unit-veto wiring.

INT fully read runtime1HANDOVERb9810411 and authenticated89members4968ec1a, all17actual process/source/output/wait chains, current and archivede88163a7/profile and34 dependencies. Check/build/list43 and all12positive memberships pass. The new direct aggregate passes19of19, including literal/character-reference context and actual semantic-error propagation. The old round_trip_styles fails before the remaining10functions. Its actual935/expected1148 XML differs only by3local71byte Word declarations. No Source or expectation was changed.

A separate archived predecessor run uses exact compiled134c b0664b7c with truthful current on-disk f0cd provenance. INT fully read HANDOVER24c0bae8 and authenticated63members92d4359d and12actual receipt/source/output chains. The literal-only old test is byte-exact and all other5017/356 inputs match. Independent decoding of its panic arrays confirms both full XML strings exactly match the mechanical failure. The mismatch predates the refactor. This does not approve a repin or remove the existing namespace-output obligation.

The prerequisite match permits the10previously unexecuted current archivede881 functions:9ordinary/positive controls pass, unit-veto retains17PASS7whole-styleRED. INT independently compares every24ACTUAL full-XML andROW line to134c and finds them identical. Prior19direct passes and memberships are consumed without replay. All12selected mechanical functions now have actual bounded evidence, with the old round-trip mismatch and7unfixed semantic failures explicit. No full gate or clean implementation review is claimed.

All execution holds ended, Sourcef0cd80ec frozen. Next author334 has read-only complete-unit wiring readiness. It must close certified unit boundaries, one actual reader/context per disjoint unit, whole-unit monotonic veto through later retargeting, typed semantic versus IO/pending errors, mandatory writer/Native precedence and real context/model/capture/drop costs before Source authorization. No consuming-unit call, error classifier, result transport, warning fix or old expectation repin is authorized yet. Full165/default/header/Native/API/resource/mutant/strict/independent/formal/final obligations remain pending. Sole plan stays draft and D1 remains open.


## Complete-unit helper source checkpoint

INT fully read unit-helper HANDOVERa6d95c87 and complete patch, authenticated15members1f25557d plus current5018tracked/357compiler inputs. Two exact inverse hunks recover entiref0cd80ec. Source7940deab adds only the private emitted-unit reader, typed error boundary and one declared24row direct aggregate. All prior43test bodies and24unit-veto vectors remain exact. No consuming reselect/close call, result widening or unit retirement is wired.

The helper uses existing root-plus-unit namespace contexts. CTStyle consumes the shared MetadataSemantic core, and DocDefaults retains ordinary capture/closure preprocessing with ancestor context. Six direct defaults rows compare full models/errors against ordinary preprocessing. Injected outer/nested IO objects test typed result transport, not actual reader IO or OOM. Existing ordinary context/model/capture allocations and M1 limits remain real, with no artificial reserve seam. Supplier admission or restored closure is observational. All24new rows remain unexecuted at this checkpoint.

Readiness2c61effaa supplies the prospective complete-unit close/veto design, without the rejected lexical map extension. Runtime controller preparation is separate, no Cargo grant yet. The first controller needs explicit profile/tool/target-idle and per-command full-output guards before execution. Original17PASS7RED and the preexisting roundtrip namespace mismatch remain unfixed, with no repin. Full165/default/header/Native/API/resource/error-priority/mutant/strict/independent/formal/final obligations remain pending. Plan stays draft and D1 remains open.


## Actual emitted-unit helper proof before consuming wiring

INT fully read runtime2HANDOVERaac04920 and authenticated99members2f122cbd, all17actual child identity/source/output/wait chains plus outer0, actual and preserved1587ad78 and42reported compiler paths plus1archive. Actual profile is opt1/debug2/assertions/overflow. Every15list/runtime command retains exact full file snapshots before and after. Current5018tracked/357compiler inputs remain exact. Final observer EPERM is preserved separately from the successful escalated final guard, with no semantic rerun. All holds ended before seal.

All24new direct rows match raw output and pass. Six DocDefaults context comparisons exercise full model/error equivalence. The admitted supplier retains unclosed r:sz in actual emitted span214..389. Under the selected root r=Word, the actual reader returns InvalidValue for its invalid integer measurement and the helper returns false. This is a real helper error discriminator, not yet a consuming namespace-plan veto. Nine injected error rows remain typed transport only, not actual readerIO/OOM.

Direct19 and four ordinary controls pass. Unchanged unit-veto remains17PASS7RED, with all24ACTUAL full-XML lines and all24ROW lines independently compared byte-exact to134c. No old roundtrip replay or expectation repin occurred. Warnings remain disclosed and no strict gate is claimed. Next is read-only final consuming readiness and independent assessment before any reselect/close result widening or whole-unit retirement Source grant. Full165/resource/Native/API/mutant/strict/formal/final obligations remain pending.


## Clean independent consuming-candidate assessment

Actual independent nonauthor /root/contract_360_fresh wrote F-X357-unit-consuming-design-pass-1.md, SHA67f5fe5e, with0defects0smells0nitpicks within the helper/consuming candidate. Its F353 authorship and prior F357 review-only contributions are disclosed. INT fully read the report and independently reauthenticated all120003shared frozen input pins plus both parallel reports. The review lease ended without a confirmation pass.

The actual helper proof and all original7whole-unitRED remain bounded. The candidate's8DD+4header consumer cases are unexecuted, with producer/context/duplicates/cursor/full independent bytes required first. Author334 now has a separate styles-test-only Source phase to append that one12row aggregate while keeping all production/helper/core code and44existing test bodies exact. No consuming Result widening or retirement is authorized yet. Source must freeze and return before any Cargo grant. Later actual behavior implementation still requires fresh independent review. Full story/formal/LOCAL/final debt remains pending.


## Actual complete-consumer RED before behavior wiring

INT fully read tests-only Source HANDOVER6def523e/append and authenticated14membersfa5def5a, current5018/357 and the exact complete inverse from e1dcf245 to7940. Production/helper/core and all44existing tests remain exact. Controller13/c1532e8f was fully read/authenticated, including whole script inverses to proven helper supervisor and current source/tool pins.

INT fully read actual runtime HANDOVER5c9fc6f5 and authenticated71members6799ee17, all5actual child identity/source/output/wait chains plus outer0, actual and preserveded226899 and42reported outputs plus1archive. Exact profile and every list/runtime full pre/post file guard match. Check/build/global45/exactnew listing pass, the one new aggregate exits101. No old unit/helper/direct/roundtrip function ran again.

All12new rows qualify their producer, selected scopes/parent, ordinary helper/decoder/cursor, expanded attributes and independent healthy/outside-unit stages. Nine pass fully. DD-word-invalid, DD-word-invalid-plus-later-wrapper and H-invalid-scalar genuinely fail complete rejected-unit preservation. INT independently matches all12raw ROWs and all12complete expected/actual XML pairs, confirming9equal3different. Those3later membership/final Rust assertions remain unreached. H-invalid-type already passes via the existing header boundary, with no new repair claim. These are discriminators of the existing D1 whole-unit invariant, not unrelated intake.

All execution holds ended. Author334 now has a distinct styles-only consuming Source phase under the clean bounded candidate assessment. Only the reviewed private result transport and certified unit helper/last subtree retirement may change. All45test bodies, helper/core and expected XML stay exact. No Source grant, metadata quota, Native/API change, repin or warning repair is authorized. The resulting full inverse must restore e1dc before separately granted verification and fresh nonauthor implementation review. Full165/resource/current Native/API/mutant/strict/formal/final debt persists.


## Actual all-green complete-unit execution

INT fully read consuming runtime HANDOVERa1f08241 and authenticated211members8ffd65bd, all27actual child identity/source/output/wait0 chains plus outer0, current and preserveda56405f9/profile and42reported compiler paths plus1archive. All25list/runtime full pre/post guards match. Global45,12positive exact memberships and all12selected functions pass on frozen0bdb.

INT independently decodes all36old24/new12 complete expected/actual XMLs from raw output, matches the paired files and verifies all expected vectors byte-exact to their actual baselines. Every full desired membership and whole-output assertion executes and passes. The former7old and3new whole-unit failures pass without test or vector changes. Healthy siblings, later wrappers/conditionals and9new positive controls stay exact. Hinvalidtype remains its preexisting positive boundary.

D1/D2 each16, closed4, late10 and compact-owner6 actual row records match their raw logs. The real4stack capacity-overflow cases and actual prior mandatory writer error pass, as does pending selected-buffer transport. Named supplied/default/alias functions pass. No invented row count is assigned where no row protocol exists. Actual successful helper model/drop logs remain bounded, with internal partial-failure allocation/destruction, root context traversal, URI/hash and finitephase work unqualified. No environment OOM, universal linearity or zero-copy claim follows.

All execution holds ended before seal. Source0bdb stays frozen, full inverse and all45tests exact. Different-author implementation assessment is next before any closure of the bounded invariant. Full165, current Native/API/proof, resources, meaningful15mutants, strict and formal/final acceptance, including the unmodified premechanics roundtrip debt, remain pending.


## Independent consuming implementation assessment and N1 correction

Actual F357 nonauthor /root/contract_331_333 reports0defects0smells1nitpick in F-X357-unit-consuming-implementation-pass-1.md, SHAff7e51c7. Its F362 authorship and earlier F353 investigation are disclosed. INT fully read both implementation reports and independently reauthenticated all151966shared pins plus report hashes. The lease ended before remediation. The bounded complete-unit wiring and exercised historical D1 domain have no new defect or smell. Full-story closure is not supplied.

N1 is a stale stage comment at styles.rs1099 saying no consuming caller exists although1373 calls it. Root performed a distinct one-comment-only correction, source05f36beb, packet6/c6dbe75c. The exact inverse restores entire0bdb and all5018/357 inputs are authenticated, with all executable code and tests exact. No Cargo or target access occurred. Actual a564 execution remains historical0bdb evidence, behaviorally applicable through this isolated comment delta without a fresh compiled-source claim. Changed N1 needs a fresh independent pass, not unchanged clean-pass confirmation. Full165/resources/current Native/API/mutants/strict/formal/final and old roundtrip debt persist.


## Clean N1 remediation assessment

Actual F357 nonauthor /root/contract_331_333 reports0defects0smells0nitpicks in changed-remediation pass2, SHA17ef96d7. INT fully read the report and independently reauthenticated all151975pins and its hash at627af75e. Lease ended and N1 is closed. Source05f36 differs from actual0bdb only by the corrected comment, with all code/test bytes exact. Prior bounded substantive assessment remains, no fresh compiled-source identity or full-story acceptance follows. Resource accounting readiness is metadata only under author334, no Source/Cargo continuation. All165/Native/API/mutant/strict/formal/final and old roundtrip debt persists.


## Finite resource observation candidate

INT fully read resource readiness HANDOVER77972475/RECIPE0cd5efae/CATALOG and authenticated6members3c26659b plus11actual current pins. All31proposed rows are unexecuted. Actual source scheduling rebuilds both unchanged selected-root contexts for every certified unit. This is source-level repetition, not a measured cost or new shipping intake. Existing CALL logs mix product calls and explicit test premises and cannot supply per-publication work counts.

Recommendation is an inert real-loop/copy-request baseline first in existing styles.rs/numbering.rs, then a separately reviewed lazy once-per-consumption root preparation. Existing decoder/hasher/partial-model internals remain explicit gaps. Do not grant quadratic quota, decline valid eligible inputs or call ordinary inherited context materialization universally linear. No Source, new reserve, public API or authority is authorized. A different actual independent candidate assessment must precede the proposed31row/6selector Source phase. Original full165/backend/Native/API/phase/mutant/strict/formal/final and old roundtrip debt remains.

## Clean independent finite-resource observation implementation assessment

Actual nonauthor /root/contract_ctx_terminal report9e9f8fbe5b93642197e3566d2eba2ac55ebe560cc39b022c0048dec6fb18e002 is0defects/0smells/0nitpicks for the inert hooks, sole diagnostic correction and compiled baseline. Root fully read both wave reports and independently authenticated all16408files/891094898bytes, exact reports and separately disclosed old24historical raw/manifest pins at570b2265. Freeze ended. Runtime2check/build0, fresh:false28929f0a exactopt1/debug2profile,15waits+outer0,43output/archive guards. Actual34schedules are12qualifiedonce-rootPASS,20failonlyfinalworkafterexactoutputpremises,2errorPASS.32fullXMLpairs and5oldcontrols pass. These are baseline work REDs, not a repaired path. Source6932702b/8e07 remains frozen. Root-context cache and finite-phase admission remain unimplemented, new normal proposal and independent assessment required before their Source. All full165/backend/API/Native/resource/mutant/strict/formal/final obligations remain. Status stays draft.

## INT bounded lazy root-context amendment

Choose the exact six-member readiness1candidate4f09dda3/RECIPE20bc6ce6, independently assessed by actual Source-nonauthor /root/contract_360_fresh in a401dd2e834811987e94c3461954ef0771b1aaf07f350168e9fc3d0834d8cd6c,0defects/0smells/0nitpicks. Root fully read the candidate/report and independently authenticated all10455files/479646675bytes plus report at3d873568, then ended the freeze. Prior candidate plan/progress pins map byte-exact to /private/tmp/s961-f357-lazy-root-context-canonical-pins1, not rewritten metadata.

This approves only a bounded private Source stage in existing styles.rs. One local StylesUnitRootContext has word_prefixes:Option<Vec<String>> and lexical_bindings:Option<Vec<(String,String)>>, no constructor/default/clone/public API. One literal None/None belongs to each styles_reselect_original invocation after old guards and its immutable selected header. Both close calls carry it to the existing helper. Preserve actual unit first event, root-prefix success-only miss, unit prefixes, root-lexical success-only miss, unit lexical bindings, then unchanged admission/classifier/ordinary style or DD reader and final unit veto. Never prepare both root values eagerly, cache Err/unit/model/result, move writer/preflight or join another publication. Root backing intentionally lasts to this reselect scope exit, before deletion planning and later Native work.

Only four old direct-helper call expressions receive a fourth fresh literal, separately inverse-proved. All old fixtures/assertions/byte vectors stay exact. Adapt fixed cfg lifetime observation to actual fill/drop with two numeric slots, disabled before census, no payload/history storage or false per-helper births. Distinguish borrowed-empty zero backing. Keep actual root miss and per-unit work counts honest. Existing31/34 cases and five controls remain, affected helper24 plus one new8row C0-C7 ordering/lifecycle aggregate are required. New-type postfix guards are not Base RED. Actual baseline20qualified work failures remain the discriminator.

Source-only author grant remains separate, followed by complete owned-hunk inverse to6932702b, other5017/356 exact and a frozen packet before any separately prepared/granted compiler. Source order, buffers, actual old/new errors and outputs must be verified. Full root-helper namespace-count complexity, per-unit context copies/capture/decoder/hash/partial-model/allocator/Source domains, M2finite-phase admission, full165/family/Native/API/mutants/strict/formal/final and unrepinned oldroundtrip remain open. No budget/role/credit/eligibility decline or full F357 approval. Status stays draft.


## INT selected M1 operational refinement7

Root fully read the sealed M1 proposal99667200/manifest4422d496 and genuinely different contract report79b5adfd, with 0 defects, 0 smells and 0 nitpicks. Select its concrete refinement of Q-F357-2a-M1 for a separately reviewed historical source proposal. This is no whole-plan approval, Source application, compiler or runtime permission. Existing B1/B2/B3/B4, M2, all165families,15mutants, API and final obligations remain open.

### Actual owners and public boundary

Use the two existing files only, current lower styles7d21bc93 and Native document6ba15d67. Add private fixed StylesPlanWork to the actual lower StylesPublicationPlan and one unit-attempt bit to the existing emitted-root record. Claim the actual closed frame.root slot before the real unit helper, including semantic refusal. Freeze model identity only during its actual emission borrow. Later phases own and bind the real conservative and optional selected Vec allocations, roles, checked ranges and metadata revisions. Equal XML, hashes, output size, copies and another operation create no new task or Source authority. No retained model pointer outlives that borrow.

Move the existing consuming algorithm into substantive private into_namespace_parts(self, publication:Option<Vec<u8>>) returning the selected Vec, existing OXML planning Result and private StylesPlanWork. The existing public selected-Vec/separate-Result method keeps its signature and drops private work at handoff. CT_Styles::to_xml uses the internal return to keep work through its actual compaction. No new public method, transferable permit, generic ledger, Source bridge, trait, feature, module or file. Private claim_phase/claim_unit check only fixed actual state/view/slot facts.

Lower phases distinguish emission, binding, GeometryBefore, real reselect/unit attempts, GeometryAfter on changed metadata, optional checked rebase, namespace walk/deletion list, selected handoff and low-level compaction. Both existing geometry checks remain. Keep genuine early raw/unproved declines, exact root/unit order, two success-only root slots, real loop/copy/capture/model accounting and old EOF/BOM behavior. No constant entry count supplies an inner-work bound.

Native private fixed StylesPublishWork begins only in the real changed-styles branch after existing source/cache classification, retaining the actual authored/source/model operands. The old conservative writer, root replay, mandatory conservative read/proof and unchanged append classifier precede main lower planning-error propagation. Native view-binding failures remain pending before that checkpoint and lose to the earlier lower error. New completion work starts only after it succeeds. No cross-crate sticky or Source ledger is invented.

Select one completion branch once. Full/no deletion reuses the real conservative read/proof. Full/deletion compacts once then actually reads/proves final bytes. Append/no suffix deletion reuses the conservative reference, assembles in place and actually rereads/equality-checks append. Append/suffix deletion compacts only wholly suffix-contained omissions, actually reads/proves the normalized full reference, assembles and rereads/equality-checks append, with no extra append writer probe. Preserve actual source prefix/tail, exact fit gap and physical length domain. Mutation binds a new revision without renewing tasks. Commit package/model/cache only after every applicable actual check succeeds.

### Storage, failure and semantic proof

Reserve all NEW F357-owned output/metadata/map/undo/frame/deletion/scratch storage before growth with checked arithmetic. Fixed phase fields and existing per-record bits have measured layout/capacity cost. Existing readers/decoders/writers/helpers receive one claimed invocation on the exact view but retain truthful inner allocator behavior. Their actual work is neither prepaid nor globally linear. No numerical allowance, eligibility decline, disabled meter or generated-as-original registration.

Retain old writer-error precedence while stopping NEW recording after first pending failure. Consumption preserves the actual selected buffer with its separate error. Keep existing Allocation and Coordinates mappings. Add only private Phase failure for reuse/wrong bound view/impossible transition/checked accounting overflow, proposed through existing OxmlError::Io(InvalidInput) without a custom payload or public error type. Pinned-toolchain representation/allocation and consumer conversion remain required proof. No format allocation before pending capture, retry or successful incomplete normalization. Preserve old error kind/order and do not claim precedence over an unexecuted counterfactual parser.

Apply the selected M2 conservative Outer-writer distinction to all four actual Native proof producers and both existing unsavable-cache retries. A proof-only caller drops unused pending plan/work without namespace planning, gaining no normalization or phase-success credit. Metadata failure never becomes persistent Unserializable. Publishing consumers consume and check their separate main plan. Preserve actual proof/read/source Arc/cache identity and call counts.

### Required discriminators and hunk limits

Own narrow hunks in lower plan/failure/emitter/root records/reselect/rebase/namespace/consume/full compaction and current Native borrowed root replay, four proofs/two retries and changed styles branch. Preserve complete current beforeimages, whole forward/inverse and every peer. Never transplant an old whole Native file. No numbering/text/Field/backend/public API seam is implicitly authorized. A concrete extra seam or unresolved contradiction returns to contract review.

Require actual production-path phase/unit refusal, equal-byte foreign allocation, real NEW reserve refusal, old/new error-order combinations, complete literal no-op/full/append/suffix results, real source/read/proof/equality counts, no partial install, and root-context fill/drop/unwind/lifetime observations. Lower real reserve-cause evidence differs from Native typed pending-error transport because dependency cfg(test) hooks are absent. No public fault API, feature or copied Native algorithm. A coupled all-layer allocator failure needs a separately authorized real driver and cannot be claimed from transport alone. New private-type guards are not historical Base REDs. Meaningful compiling bypass mutants and full existing campaigns remain due.

The existing HLD03/04/10/14 impact list remains mandatory, including styles-domain ownership versus Source, exact namespace exception, API/error/package disclosure and unchanged final riders. All formal lifecycle, provider ancestry, strict/scoped/full, immutable49baselines, Word/schema/bindings/CLI/WASM, quiet final-source resources, CI, three-host SemVer/F-X321 and sprint review/close remain pending.

## INT proposed publication-observer lifecycle refinement

Q332 identifies an observation defect in the new historical Native campaign.
The public styles-only to_bytes path prepares a clone and returns its saved
ZIP. Receiver replacement depends on field normalization. The discarded
old ZIP is unobserved and cannot be reconstructed as accepted output. This
refinement selects test observation owners, with no product save/cache or
normalization change. All eight existing normal/template times
full/append times no-deletion/compaction tuples, New/Added whole-XML literal
oracles, mutation/input premises, counters, lifetimes and immutability
requirements remain mandatory. No tuple, literal or failed history is removed.

### Public artifact and actual prepared owner

For each of the four normal tuples, retain the actual returned to_bytes ZIP
and extract its real styles part through the existing OpcPackage reader.
Compare those bytes with the unchanged independently authored whole-XML
literal. Capture the actual changed-operation work/lifetime observations
before any oracle parse, reopen or companion operation. The input receiver's
retained package is not this returned artifact. A reopened saved document is
a distinct owner, not access to the discarded internal candidate's cache.

The same normal tuple separately obtains an actual prepared publisher from
the existing private staged_current_output(None), on the unchanged authored
input. This is a separate real preparation and counter window, not an
inferred cache and not free work. Retain its returned candidate and actual
normalization Boolean. These styles-only fixtures require false, and their
normal receiver retains its input part/cache identity. An unexpected
normalization or wrong companion branch fails that premise without skipping
the tuple or relaxing its counts. The prepared publisher's actual part must
match both the same fixed literal and the actual primary public artifact.

For each of the four template tuples, the actual document mutated by existing
prepare_staged_template_package is already the prepared publisher. Preserve
the real operation/lineage/source setup and require its styles-only
normalization premise. Inspect that actual prepared owner. Its output has
the same unchanged whole-XML literal requirement. No private normal companion
is substituted for a template preparation or public normal save.

### Work, cache, lifetime and repeat boundaries

The eight primary changed-publication operations remain four public normal
saves and four explicit template preparations. Four additional normal
prepared-publisher companions have their own changed-publication observations.
Each operation independently retains the existing expected recipe:

| Branch | Reads | Proof writers | Steps | Lifetime vector |
|---|---|---|---|---|
| Full, no deletion | 1 | 1 | 1 | 0,0,0,0 |
| Full, deletion | 2 | 2 | 4 | 1,0,0,0 |
| Append, no suffix deletion | 2 | 1 | 4 | 0,0,1,1 |
| Append, suffix deletion | 3 | 2 | 7 | 1,0,1,1 |

The main authored writer is additional to proof writers. Existing branch,
pending, actual read/proof, foreign-view, owner-drop and legitimate
reference-plus-append coexistence assertions remain. Snapshot and assert
the real FX282, private-work and Weak observations per operation before
reference/oracle work. No zero vector represents an unreached operation.
The extra four preparations and all ZIP/oracle reads retain actual test
costs and gain no Source allowance, pooled task right or performance credit.

Cache, parsed-model equality and byte-Arc identity are asserted on each of
the eight actual prepared publishers. Its cache bytes must be the actual
installed package Arc, parsed model must equal the actual published-part
read, and proof must be Serializable. Full publication retains its actual
authored emitted_model relation. Append retains no emitted_model and its
actual reread model is both publisher styles and cache parsed owner. Perform
oracle parsing only after the measured window, without using it to generate
the fixed expected XML or retroactively populate the publication cache.

For each prepared publisher, reset the observation window and make the real
public repeat save. Retain its returned ZIP and compare its actual styles
part with the same literal and prepared part. Require the existing zero
style-read/proof/no-new-owner repeat assertions on this cache-bound owner,
including unchanged cache/package identity and original-source immutability.
This does not promise zero work for repeated saves on an uninstalled authored
receiver. The additional eight repeat saves have separate zero-style-work
windows, with all their actual non-style work still real.

### Bounded later source and remaining qualification

A separately directed source3 may correct only the new Native campaign's
owner selection, artifact retention and per-operation observations, plus the
selected Q330 brace-only warning repair in lower styles.rs. Preserve the
complete Native2385377-byte production prefix, all other production code,
all existing fixtures/literal vectors/assertion obligations and unrelated
tests. Preserve Q325 actual owner releases, Q326 doc-hidden attachment, old
error checkpoint, four proof producers, two retries and all original
phase/view rights. Required assertion operands name their real owner, never
a stale receiver or invented cache. The lower Q330 repair removes only the
two redundant outer braces, retaining cfg(test) observer calls20/23 and the
real lookup. No new API, module, production observer or changed product
publication behavior is selected.

All eight primary tuples, four separately charged normal companions and
eight prepared repeats require real reached observations. A failure or
missing premise stays nonzero and leaves later rows unqualified. No source,
syntax/compiler/body authority or clean verdict is supplied by this text.
Separate changed-contract assessment, Root source3 direction, full byte
ownership and changed-source review precede application/build/body grants.
Reuse unaffected valid finite evidence only with its exact applicability
record. Complete M1/M2/full165, coupled allocator proof, remaining
Native/API/Field/backend/B4/resources/mutants, HLD/formal/provider/Base and
all final sprint obligations remain unchanged. Sole plan stays draft.

## INT proposed append-fixture admission refinement

Q333 is a fixture/contract premise defect. Source3's fixed styles source lacks
xmlns:r, while appended_styles_source_ranges requires both canonical Word
and relationships root bindings. Its actual first append-labelled normal
primary therefore took full fallback and failed the unchanged append recipe.
The old source, assertion, raw failure and discarded-ZIP limit remain exact
history. Adding one declaration is a necessary repair candidate, not evidence
that the remaining classifier predicates pass.

This selects a bounded fixture contract only. The sole plan remains draft.
The complete proposal, literal files and source-backed admission trace are in
/private/tmp/s961-f357-append-fixture-contract-proposal1. No product classifier,
parser, publisher, ownership rule or public namespace requirement changes.
A styles part without xmlns:r remains a supported ordinary full-fallback input.
No source repair, application, compiler, body or Q333 closure follows here.

### Exact literals and unchanged positive denominator

Retain the original147-byte SOURCE as ORIGINAL-MISSING-R-SOURCE. Retain both
existing full-publication inputs and New whole-part oracles unchanged. Only
append-positive rows select the separate225-byte APPEND-POSITIVE-SOURCE:

```xml
<w:styles xmlns:w='http://schemas.openxmlformats.org/wordprocessingml/2006/main' xmlns:r='http://schemas.openxmlformats.org/officeDocument/2006/relationships'><w:style w:type='paragraph' w:styleId='Base'></w:style></w:styles>
```

It differs from the original by exactly the78-byte relationships declaration,
including its leading space. There is no declaration, BOM, whitespace, opaque
root child, root metadata or suffix trivia in either source. Both have one
started Base paragraph style with no name/default/properties/raw metadata.
The positive root has exactly the two correct declarations in w then r order.
No default namespace, alias style/root, local w rebinding or trailing particle
is substituted.

For append positives, keep the actual public StyleBuilder::paragraph Added
producer. Base remains unchanged. The compact partner keeps the existing
keep_next=true typed PPR plus exact rank20 modeled PPR bytes. It does not
insert PPR into the old Base. Full/no-deletion still changes Base name to New.
Full/deletion keeps its original Base PPR source and name change.

The four positive output literals are complete independent files in LITERALS:
FULL-NO-DELETE-EXPECTED, FULL-COMPACT-EXPECTED, APPEND-NO-DELETE-EXPECTED and
APPEND-COMPACT-EXPECTED. The two full oracles remain their original exact
HEADER/New/property bytes. The two append oracles retain every byte of the
new225-byte source, insert only the fixed generated Added style before the
root close and contain no XML declaration. The compact append oracle has
exactly `<w:pPr><w:keepNext/></w:pPr>` inside Added. Expected values must come
from those fixed whole literals, never from actual writer/classifier output.

Keep all eight primary positive tuples: normal/template times full/append
times no-deletion/compaction. Keep all four separate normal prepared-publisher
companions and all eight prepared-owner public repeats. The final positive
coverage stays exactly8/4/8. Normal public ZIPs and actual prepared publishers
retain the previously selected distinct owners, complete literal comparisons,
false Field-normalization premises, source/receiver immutability, cache-byte
and parsed-model identity and Serializable proof. No fallback or negative
window counts toward an append-positive slot.

### Every actual append-admission gate

The later source proposal must demonstrate the following complete conjunction
for each actual append-positive recipe, not just the added binding:

1. Constructor/template setup preserves the exact current styles source part
   and its actual cache-byte Arc. Its ordinary source model has one Base,
   doc_defaults=None and empty root extra_xml. The cache source parse is the
   actual current source model. No emitted-model cache hit hides publication.
   Public add_style succeeds, keeps the complete old Base model equal, adds
   only Added and leaves the source part unchanged. The current authored
   style count is2 and the actual generated parse count is2, both greater
   than the source count1. Both authored and generated models preserve the
   source defaults and root extra_xml. Both complete old-style prefixes
   compare equal to the source model. These are full CT_Style equality checks,
   not just ID/name agreement.
2. The real conservative full_publication_plan succeeds. Actual root replay,
   mandatory conservative read/proof and classifier occur in their old order.
   Main lower planning errors and Native binding debt retain their selected
   checkpoint precedence. No pending injection or proof-only normalization
   result supplies a positive premise.
3. Both actual scanner operands are UTF-8. The source and generated roots are
   explicit nonempty lexical w:styles, with exactly correct xmlns:w and
   xmlns:r values. Their sorted namespace declarations agree. A declaration,
   when present on the generated operand, is UTF-8. Both whole scans finish
   at EOF with closed root and zero depth. No non-whitespace root text,
   top-level CDATA/entity, DTD, second root, local w shadowing, alias Word
   style or later root particle is present. The one source and two generated
   direct lexical w:style spans match the actual model counts. Nested or
   foreign lookalikes cannot supply these counts.
4. The actual insertion is214, after the old source Base close. Generated
   Added suffix ranges are269..348 without deletion and269..447 before
   compaction. The actual conservative whole operands must equal the fixed
   APPEND-CONSERVATIVE-NO-DELETE359-byte and
   APPEND-CONSERVATIVE-COMPACT458-byte literals. Their suffix lengths are79
   and178. Checked source-plus-suffix lengths are304 and403, both exactly55
   below the corresponding conservative allocation length. Require actual
   nonempty in-bounds suffixes, in-bounds insertion and successful checked
   arithmetic. Do not infer fit from model counts or set a larger quota.
5. The no-deletion lower result has no omissions. The compact partner's
   actual sole omission is344..415, the71-byte redundant Word declaration
   wholly inside Added's suffix. No range straddles or lies outside the
   selected suffix. The actual post-compaction full reference is387bytes,
   the suffix is107bytes and assembled output is332bytes, still with55bytes
   of fit slack. No-deletion reference/output are359/304bytes. Actual
   assembly retains the selected allocation, copies the original prefix/tail
   and generated suffix and rereads equal to the actual full reference model.
   No new writer probe or generated-as-original registration is introduced.

These numeric operands are literal fixture geometry, not resource ceilings or
observed runtime successes. If actual production output, model or omission
geometry differs, the premise fails and returns to contract resolution. Do
not replace a literal from that output, manufacture Some or relabel fallback.

### Qualification ownership and actual measured windows

A later tests-only source may use the existing private fixture producers and
actual CT_Styles::full_publication_plan, conservative_xml,
retain_styles_root_attributes, into_namespace_plan, CT_Styles::from_xml and
appended_styles_source_ranges to qualify each concrete route/compact recipe
on a separate fresh twin. Compare its real operands/results with the fixed
literals and complete models above. Existing APIs are named here, not newly
created. Any proof writer is its actual conservative proof role, without
normalization credit. Disclose all real setup writer/read/proof/scan and
allocation costs. Drop that complete twin, selected bytes, plans, parsed
models and references before constructing the fresh measured subject. Carry
no cached result, model owner or acceptance token into the real window.

Also arm the already existing begin_style_append_observation/end observation
around each actual changed publication window, ending before ZIP/model oracle
work and restoring prior test state on error/unwind. It stores fixed scalar
counts/extents only and adds no production call or retained model. Require
one qualified real classifier attempt, counts1,1,0,0,0 and invalid=false for
append positives. Actual source/generated probe lengths and reader advances
must be225 and359/458, with two old-prefix equality dispatches. Actual moved
suffix/copied-source extents are79/225 or107/225. This observes the real branch,
not a second classifier invocation on the measured subject. The genuine
branch, read/proof, phase, pending, copied-work and Weak assertions remain.

| Positive branch | FX282 counts | Native branch/read/proof/copied/steps/pending | Weak vector |
|---|---|---|---|
| Full/no deletion | 1,2 | 1,1,1,0,1,0 | 0,0,0,0 |
| Full/deletion | 2,3 | 2,2,2,329,4,0 | 1,0,0,0 |
| Append/no suffix deletion | 2,2 | 3,2,1,304,4,0 | 0,0,1,1 |
| Append/suffix deletion | 3,3 | 4,3,2,719,7,0 | 1,0,1,1 |

The copied values follow actual retained-byte compaction and source/suffix
assembly. Existing phase/owner checks and all old counts/lifetime obligations
are preserved. Snapshot before reference/oracle work. Extra twin or observer
work is neither free nor a measured publication. Hold no additional actual
conservative/reference Arc that changes the required Weak liveness.

Every actual prepared owner still has its byte-Arc installed in its package,
its parsed model equal to an actual published-part read and Serializable proof.
Append has emitted_model=None and identical publisher/cache reread model Arc.
Full keeps its actual authored emitted-model relation. Each real prepared-owner
repeat retains actual returned ZIP/literal/cache/package/styles identities,
zero FX282/style-work/Weak windows and original-source immutability. The
existing classifier observer must also record zero attempts/extents on that
repeat. Zero applies only to a reached unchanged prepared owner.

### Paired original missing-binding fallback controls

Preserve the complete original source3 source/assertion/raw/nonzero and actual
first fallback at 9e7ec8. Its third primary counts1,2 and full branch are real.
Its saved returned ZIP, later lifetime, companion and repeat remain unobserved.
No new expected literal or passing control is backdated into that run.

Separately pair every append-positive route/compact recipe with the exact
original147-byte missing-r source and the same public Added/PPR mutation.
Use fresh actual normal/template setup and publication owners. This adds
four negative primaries, two normal prepared companions and four prepared
repeats, tracked separately as4/2/4. It does not replace or enlarge the positive
8/4/8 denominator. These additional paired windows are unexecuted obligations.

Require identical nonnamespace model/count/prefix premises and successful
mandatory writer/read/proof. The missing-r source still has one canonical
w:styles root, correct Word binding and valid Base. The existing classifier
observation must show one actual declined attempt, counts1,0,1,0,0,
invalid=false, two prefix comparisons, source probe147/advance81 and zero
generated probe/advance/assembly extents. This discriminates the actual source
root gate after model equality rather than assuming its first return. The
separate twin checks all other lexical/count/fit premises. Its intentionally
absent r also makes the source/generated declaration vectors unequal. That
consequence is not claimed equal or reached after the earlier root refusal.
Hypothetical fit slack is133bytes, so this is not a length refusal.

These real fallback windows require full/no-deletion branch1 with counts1,2,
work1,1,1,0,1,0 and Weak0,0,0,0, or full/deletion branch2 with counts2,3,
work2,2,2,387,4,0 and Weak1,0,0,0. Their independent complete whole-part
oracles are MISSING-R-NO-DELETE-EXPECTED359bytes and
MISSING-R-COMPACT-EXPECTED387bytes. Require actual returned ZIP/prepared owner
agreement, false normalization, full emitted-model/cache identity and reached
zero-style-work public repeats exactly as for real full publishers. They gain
no append-reference lifetime or append-coverage credit. Any earlier refusal,
wrong prefix count or different branch fails the paired premise.

### Boundaries after this contract

This is a proposed sole-plan append and fixed fixture decision. Different
independent contract assessment and Root adoption precede any full paired
source proposal. Independent source assessment, exact application, normal/test
compilation, nonempty discovery and actual positive/negative bodies remain
separate. No new product hook or owner is selected. No source or runtime runs during
this contract phase.

Preserve all source3 lower successful finite evidence and reached full Native
windows with their original artifact applicability. Q330/Q332/Q333 and every
remaining finite/formal disposition keep their separate actual requirements.
Complete M1/M2/full165, coupled real allocator/error driver, Native/API/Field/
backend/B4/resources/mutants, current-provider/Base ancestry, HLD, strict/
scoped/full, immutable49baselines, Word/schema/Python/bindings/CLI/WASM, quiet
final-source resources/RSS/timing, hosted CI, SemVer/F-X321, sprint review and
close remain. No product admission change, Source allowance, quota, new
module/file/API/cache, performance claim, whole-plan approval or formal
state change follows. The contract author is recused from its independent
assessment.

## INT proposed one-pilot coupled allocator attribution contract

Root has finitely adopted Q333's actual4+4twins,positive8/4/8andseparatefallback4/2/4 under independent be8014cb. This does not finish M1/M2 or approve the draft. Preserve the original failures and applicable finite evidence without confirmation reruns.

Root selects as recommendation one narrow private instrumented cross-crate attribution seam. The complete proposed contract is `/private/tmp/s961-f357-m2-coupled-allocator-contract-proposal1/REPORT.md`. It is private characterization design only. Different independent contract assessment and Root adoption precede source preparation, then a different source assessment and separate genuine compiler/body grants precede any execution. No public product API/feature, formal implementation, application or runtime authority follows from this append.

The one named future consumer is regression_test::f357_m2_coupled_record_reserve_native_proof_and_publication in the existing integration entrypoint. Its private cfg rdocx_f357_m2_coupled_pilot may instrument only current lower styles.rs, Native document.rs and existing regression MeasuredAllocator. No new file/module/binary, dependency cfg(test), public fault API, Source allowance, feature or global callback registry is selected. Default/unarmed product paths remain unchanged, while instrumented source/artifact applicability and all hook costs are explicit.

Two exact Native call contexts are the changed-styles authored main full_publication_plan and its actual conservative parsed-model proof full_publication_plan. Fixed nonallocating private link observations join those real model identities to the actual lower recorder/roots Vec object, active role2/start plus model_next[2]=1 proving first index0, Base style root, parentNone, len0/capacity0 and unchanged try_reserve(1). The allocator receives the actual dynamic owner/request envelope on the same initialized test thread. It returns null once only for that qualified real request. No Layout-only guess, allocation ordinal, backtrace, request replacement with usize::MAX, fabricated OOM or typed Native pending flag qualifies.

Require an actual allocator request/refusal, actual returned reserve Err, unchanged record storage and actual pending Allocation while the original conservative writer continues. Scope enter/leave callbacks neither allocate nor decide product behavior. They retain only fixed scalars and restore prior state on return/unwind. An unmatched or unexpected request is UNQUALIFIED, never a skipped row or another fault opportunity. Faults disarm before formatting/oracles/ZIP reads. Existing header/generation/deallocation behavior remains exact for unaffected allocations.

Use the exact147-byte ORIGINAL-MISSING-R-SOURCE and public Added mutation, with the independently authored359-byte MISSING-R-NO-DELETE-EXPECTED literal. One pilot has four fresh actual public to_bytes schedules: healthy, real conservative-proof-only reserve refusal, real authored-main reserve refusal, and authored-main refusal followed by the existing actual malformed started-border writer error on Added. The latter witness uses existing public StyleBuilder paragraph properties, not private Native model mutation or an injected Error.

Proof-only must demonstrate its actual lower pending Allocation and outer writer success, unused plan drop without namespace consumption, actual Serializable conservative proof and successful fixed literal output. Main refusal must retain conservative bytes and original root/read/proof/classifier order, then propagate actual OutOfMemory before mutation/install. The old writer failure must win in its actual earlier stage despite the reached Base recorder fault. Failure retains actual receiver part/model/cache identities and bytes, with no successful ZIP. Every observation comes from its existing consumer stage, with no second writer/parser or retained Arc owner added by instrumentation.

This is deterministic actual allocator refusal serving a real fallible reserve, not environmental OOM, recoverability of infallible allocations or a universal transitive allocator theorem. A different pinned-backend request shape is a factual premise failure returned to INT. No source correction or expectation weakening is automatic. Success would qualify only this exact instrumented pilot. It cannot stand in for the uninstrumented binary, four original proof sites, two unsavable retries, fresh constructor, final/reference helpers, other reserve owners or all165families.

The full current three-file beforeimages, owned forward/inverse source proof, all peers, default-cfg preservation, fixed literals, current Native/provider composition and all earlier failures remain mandatory. No source is authored by this append. Complete M1/M2/full165, actual current-provider/Base ancestry, rich/API/Field/foreign/Source/error consumers, meaningful15mutants, B4 actual49leaf/render comparison, HLD, strict/scoped/full and all Word/schema/installed/resource/CI/SemVer/F321/review/close obligations stay pending. The sole plan remains draft and the all-drafts formal implementation barrier remains binding.


## Bounded append-positive coupled characterization group

Selected after independent contract pass2 d455637c. This is draft qualification only, with no formal claim or source application grant.

# Prospective F357 append-positive coupled group

## Selection boundary

One future named test consumer is `regression_test::f357_m2_append_admission_preserves_coupled_failure_priority` in the existing integration entrypoint. This name is prospective, not an existing callable or a report of implementation. Use existing private cfg rdocx_f357_m2_coupled_pilot and its existing lower/Native/MeasuredAllocator linkage. No feature/module/file/API, extra Source allowance, role number, new reserve owner, synthetic pending/error, global fault registry or public product change is recommended.

Root must select this recommendation and obtain an independent contract assessment before source preparation. A separately assessed exact source variant and separately issued recovery/application/compiler/discovery/body grants precede execution. This document grants none of those actions. The all-drafts formal implementation barrier remains.

## Fixed input and operations

Use complete independent literals APPEND_SOURCE.xml.txt225bytes, CONSERVATIVE_NO_DELETE.xml.txt359bytes and APPEND_NO_DELETE.xml.txt304bytes, all text-copied from existing N:64006 through N:64009 with exact provenance in LITERAL-PINS1.json. The selected source has canonical r and w bindings, one Base paragraph style without name/properties, and the original single-quoted lexical form. Do not derive expected output by running the candidate or weaken it to parsed equality.

Prepare each schedule freshly while disarmed: public Document::new, seed.to_bytes, existing f249_package extraction, actual package.set_part of the225-byte styles part, actual package.write_to_buffer, public Document::from_bytes of that exact ZIP, then public StyleBuilder::paragraph Added/Added via document.add_style. Assert public Base/Added/style-count shape before arming. Preserve current public open/cache construction and all constructor/save/parser costs as setup costs. Do not move setup work inside the fault interval or call part_xml as a raw getter.

Use three fixed fresh generations, healthy role0, conservative proof role2 refusal, authored main role1 refusal. Only the single actual document.to_bytes call occurs while armed. Use existing Scope.finish before trace formatting/assertions/oracle ZIP extraction. The three schedules may share one existing integration-binary child with uncaught assertions and individually printed generation/result rows. A failure aborts the child and cannot be reclassified as a pass for unreached schedules. No timing threshold, ordinal, Layout-only filter or typed Error injects a failure.

## Exact real attribution and source observation

Retain all existing envelope criteria: actual initialized target thread, actual model/Native role, actual recorder and roots Vec object, lower active role2/start, first Base root/model index, parentNone, empty len/capacity, unchanged try_reserve(1) and first selected occurrence. Consume one real permit, record allocator request/null, actual returned reserve Err, unchanged storage and actual private pending Allocation. Native role2 and lower role2 are distinct. Layout remains post-attribution evidence. The actual current224/8 shape is a pinned premise to be observed, not a broader allocation selector. Any mismatch is unqualified and returned to INT.

N:31185 already borrows actual receiver styles source part and cache without cloning Arc owners. Recommend one additional distinct225-source equality row from that same borrowed part, only under the existing private cfg. It must record the actual snapshot kind plus full-literal225 equality and actual receiver/package/source identities, with no allocation or writer/parser call. Preserve original147 kind32 emission/Boolean/arguments and all old consumers exactly. The new test must explicitly assert original kind32 false rather than reinterpret it. Name/select a genuinely unused event kind only after a complete source protocol inventory in later source preparation. This contract intentionally does not assign a possibly colliding magic number. No general source-observer callback registry is introduced.

Require actual225 equality at before30 and after31 and the actual pre/post receiver owner graph equality for all three schedules. Returned success terminal33 must preserve the established graph and source for this exact setup. Existing fields remain the actual styles Arc, package part Arc/len, cache bytes/parsed/emitted model identities and proof state, not merely pointer-to-pointer equality without source bytes. An unexpected normalization or graph change is a premise failure, returned with genuine evidence, never repaired by weakening expectations. Do not infer an installed prepared cache from these observations.

## Three discriminating outcomes

| Schedule | Required reached actual behavior | Required result |
|---|---|---|
| Healthy append | Both actual main/proof plans finish without pending, full359 comparisons true, real root/read/proof stages21/22/23 ordered, real classifier24 append=true and omissions success, source225 unchanged | Actual successful ZIP styles exact304 literal. This output plus actual branch establishes append execution, not a counter-only claim. |
| Proof-only refusal | Main succeeds before distinct actual proof-model entry. Actual proof reserve Err/pending precedes its own completion and original writer-success return. That unused proof plan has no namespace consumption, real Serializable result23 is true, classifier24 still append=true | Successful same304 literal, unchanged receiver/source graph. A proof-only new planning error is not cached as semantic Unserializable. |
| Main refusal | Actual main reserve Err/pending precedes actual outer writer success. Retain full359 bytes. Real root replay, selected conservative parse, distinct healthy proof and real classifier24 append=true all occur before omission propagation | Actual OutOfMemory and no successful ZIP, no append assembly/read/commit or receiver installation. Source225 and actual receiver graph remain exact. |

The last row proves only the actual new pending error propagates after true classifier. It supplies no old-root/read/classifier failure partner. The current malformed writer row already proves one earlier error with the missing-r input and is not gratuitously repeated. No claim is made that a new early error state is publicly constructible without a genuine source-backed recipe.

For main/proof refusal keep existing owner-causal assertions, own completion association, original writer-order distinction, no gap and one refusal. For successful output extract the actual returned ZIP only after disarming and compare the whole fixed304-byte part. No source-derived predicted stream count can become an actual full event count. Record complete actual rows and exact observed count, actual exit and raw streams. If a new row exceeds fixed capacity, do not enlarge or silently drop events without separate assessment. The current256-row buffer is a premise to verify.

## Costs, applicability and restoration

The prospective new observation adds one fixed225-byte comparison and callback per actually reached receiver snapshot for this exact input. Preserve the original147-byte comparison and every existing production/default path. Added callback/scalar-buffer costs remain instrumented characterization costs, with no no-allocation theorem or throughput claim. Lower source, allocator header/generation handling, TLS/gate implementation and all original four-schedule assertions remain byte-exact. Q-S961-INT-352 additionally selects one shared cfg-only test mutex and one disarmed entry guard in each of the old and new test functions. Each guard lasts through its complete schedules and restoration assertions. These test-only additions must preserve every other original byte. Source changes stay within the existing Native observation hunk and regression entrypoint. Both tests must also pass together with ordinary parallel test-thread selection. This checks test compatibility and does not qualify broader runtime concurrency behavior.

A source proposal must prove whole before/after, exact inverse, all peers and non-cfg production preservation against the genuine current source generation, plus current lower/Native/provider applicability. Do not replace whole files from old M1 drafts. Compile the affected integration artifact once under the same disclosed private profile, then batch only these three new schedules. The previously adopted M1 and four-schedule pilot retain their exact source-applicability limits. Compiler success cannot stand in for body success, and body success cannot waive the remaining acceptance inventory.

Require gate0, no permit/reserve/selected/depth/model/role residue and previous TLS state restored after every normal return. A genuine failure or assertion panic is preserved with the original exit and evidence. This group intentionally does not prove deliberate unwind, concurrent foreign exclusion, overlap rejection, installed pthread implementation, universal OOM handling, all reserve owners, constructor/open/cache/retry consumers, all165 families, full source permission or final acceptance. Those debts remain named in REPORT.md and the sole plan.


## Current append qualification source preparation selected, 2026-11-21

Root read the complete ordinary-resumption facts and exact current nine-path comparison. The later append proposal bytes remain unrecovered. Existing Q352 requires shared test serialization and is not a new finding. Select only a fresh scratch proposal on literal current HEAD, reconciling the authenticated previously assessed F357 prototype and three-path M2 instrumentation layers while preserving integrated F342/F371 and current Field. No whole old file may replace a conflicting current source without exact hunk reconciliation.

Freshly author the selected225-input,304-append and359-conservative three-schedule contract with the original147 kind32 preserved, a distinct positively inventoried225 observation, and Q352's shared cfg-only mutex and both disarmed entry guards. Preserve all other old assertions and actual fault/restoration semantics. No live source, target, compiler or body is selected. Independent source assessment precedes any ordinary integration qualification. No new public API, work role, allowance, fault mechanism, full M1/M2 or all165 acceptance is selected.


## Current append actual qualification selected, 2026-11-21

Root read and adopts independent current-append-source-pass-1 with zero defects, zero smells and zero nitpicks. Select a fresh literal HEAD export with only the nine reviewed afterimages, authenticated complete before/prepared5567 bytes and executable modes, preserved current Field and provider ancestry. Use a new exclusive source/target and the reviewed private coupled-pilot cfg profile. Compile only the existing regression_test integration artifact, positively discover both entries and preserve their actual first-stage outcomes. The ordinary combined compatibility run must include both entries with parallel test threads, never a single-thread override. No old controller, runner or process probe is selected. Existing earlier four finite passes remain historical, with no full M1/M2/all165/formal/final claim.


## Finite current append qualification adopted, 2026-11-21

Root read and adopts independent current-append-runtime-pass-1 with zero defects, zero smells and zero nitpicks. Fresh source/target compilation and own positive catalogue precede an ordinary combined run of both entries with two test threads. Both tests and all seven schedules pass: fresh append5/6/7 and coupled1/2/3/4, with no trace gap. The new cases complete the selected225/304/359, actual owner-qualified reserve/refusal, error priority and restoration assertions. This supplies the finite Q351 append group and Q352 ordinary compatibility evidence. It does not assert actual mutex contention, universal concurrency/unwind, full M1/M2/all165, shipping API, allocator/resource or formal/final approval. Existing source and wider requirements remain substantive.


## Nested field declaration citations, Q-S961-INT-410

INT registers Q410 under S96.1 F-X357 and adopts full-family-contract-pass-1 N1. The independent assessment reports0defects,0smells,1nitpick. Five nested inventory declaration_line values point to their struct header rather than first field. Preserve original10member9e4dc777 and the complete ended review. Correct only CT_PBdr.top369to370, CT_Tabs.tabs741to742, CT_TblPPr.left_from_text790to791, CT_TblBorders.top269to270 and CT_TblCellMar.top476to477 in a separately sealed supplement. Keep every165 field disposition, all23 nested rosters, contract/API/reader choices, source and runtime identities unchanged. Independently assess the actual correction before claiming a completely clean contract pass. No product finding, source grant, formal status change or rerun follows. NextQ411.


## Current governing contract, 2026-11-21

Root fully read and adopts the substantive F357 full-family contract after independent pass1 and citation-correction pass2. Pass2 reports zero defects, zero smells and zero nitpicks. Q410 is resolved by the separately sealed five-citation supplement681a2a7c, preserving original10member9e4dc777 and both ended reviews. The governing text below incorporates that complete proposal as this sole plan's current contract. The all165 owner/source-reference and23-type nested projection inventories are mandatory implementation work lists. Use the corrected nested inventory for its five declaration references.

This section supersedes the historical r3 consuming Result tuple, the representative three-scalar/five-table observation subset, the same-occurrence-only grouped attribute witness and the exactly-one-inner-semantic-read wording. One claimed complete-unit attempt remains. Distinct actual views/contexts use two real readers and temporary concrete models, with truthful costs and drop lifetime. Existing M1/refinement7 pending metadata and actual old M2 outward error priority remain. Existing tests and historical failed/fixed evidence are preserved with their own applicability. None is relabeled as new all165/two-reader execution.

The exact public surface is the opaque StylesPublicationPlan, full_publication_plan, conservative_xml, consuming selected-Vec plus separate planning-Result tuple, and existing Core QName implementation promoted to public. The existing lower document.rs sectPr observer plumbing is an explicit existing-file scope addition. F357 remains the sole QName export owner. F355 must consume its genuine completed integrated provider before using that API. Reconcile that formal dependency at the batch approval boundary, with no separate export story or duplicate implementation.

Formal design status is approved after the independent sole-plan reconciliation and INT sprint design disposition. There is no source grant. Source/type/storage/reader-count/error/drop feasibility and full required local implementation qualification remain pending. Complete suites, external oracles,49 XML/render comparisons, Word/SDK/installed/CI/resources/SemVer/F321/F286 and sprint final gates run in the final integrated union under WORKFLOW. They are not prerequisites for claiming an unperformed prototype result. The older prototype-before-approval language does not require final integrated work during design.

### Current HLD impact additions

Retain the existing four-file HLD impact list. HLD03 must describe the active-layer observation, one attempt/two actual view readers, conservative/read/classifier/planning order and real temporary lifetime. HLD04 must state the exact selected-root producer-declaration exception and every raw/foreign/unselected/Source exclusion. HLD10 must list the exact public tuple and Core QName signature once and disclose the existing fresh constructor expect boundary. HLD14 must retain every165 field and admitted sectPr/nested owner, exact proposed scope and provider edge. Update these files before worker verification, without claiming implementation here. No source module/file, model field, crate, trait, generic, flag, Source credit or input quota is selected.

### Source identities for the current contract

Supporting contract root: `.claude/scratch/F-X357-full-family-contract-20261121/`, manifest9e4dc7770f1b617ba810c0c2578666ed6ec42c5644fe4c90df5484cfe9d99376. Its PINS.json binds the source paths and hashes, ALL165-OWNER-MAP.json and FIELD-SOURCE-REFERENCES.json bind every field, and NESTED-OWNERS.json binds the concrete nested families. Use `.claude/scratch/F-X357-q410-nested-citation-correction-20261121/NESTED-FIELD-PROJECTION.json`, manifest681a2a7c22e1141d1745b0c68e9232d61a8675448f49be3f1286af88c6d4e01a, for the corrected23-type declaration references. Other original packet members remain unchanged.

Use S for the frozen prepared lower styles.rs, R for run_properties.rs, P for paragraph_properties.rs, T for table.rs, B for borders.rs and N for prepared Native document.rs. X is prepared Core xml.rs. D is unchanged canonical lower document.rs. Full paths/hashes are pinned. The prepared source is the assessed current HEAD2e9 composition, not canonical installed implementation. Only Root may adopt this contract, change HLD/dependencies or authorize source.

The prepared source root for S/R/P/T/B/N/X is `.claude/scratch/F-X357-current-append-source-prep-20261121/PREPARED/`. S/R/P/T/B resolve to its `crates/rdocx-oxml/src/styles.rs`, `run_properties.rs`, `paragraph_properties.rs`, `table.rs` and `borders.rs` respectively. N resolves to its `crates/rdocx/src/document.rs`, and X to its `crates/oxml-core/src/xml.rs`. D is canonical `crates/rdocx-oxml/src/document.rs`. Prepared citations are not canonical implemented API or runtime evidence.

### Current detailed contract

## Governing behavior retained

B1 remains the exact selected-qualified-modeled-root namespace exception, including original producer declarations. At full styles publication only, remove a namespace attribute and exactly one validated preceding XML separator only when the actual emitted parent already binds that exact prefix to the same decoded URI. Default is a distinct prefix. Another prefix with equal URI is insufficient. Preserve every other byte, value, quote/entity spelling, whitespace, required binding, ordering, unknown/raw descendant and schema behavior. No QName/value rewrite, generated-origin inference or equality-based ownership.

B3 remains conservative writer and Native root replay first, actual conservative read/proof and unchanged append classifier before any main planning error or compaction. Full deletions affect only proved eligible roots. Append applies only wholly suffix-contained omissions, preserves the old physical source prefix/tail and unchanged fit domain, builds the real suffix-only reference when needed and actually rereads/equality-checks append. No authored snapshot substitutes for an actual read. Unchanged/no-op/cache-hit paths do not schedule a new full publication. No API here grants Source/Field/JSON input, work, quota, role, copy entitlement or output-as-input credit.

M1/refinement7 retains fixed actual phase/view ownership and one claimed attempt per closed style/default unit, including semantic refusal. New F357-owned metadata/output/undo/scratch growth is checked and reserved before growth. Existing reader/decoder/writer/hash/partial-model internals retain truthful allocation behavior. No universal transitive prepayment or linear-memory/time theorem is asserted. No new public fault mechanism, slot enum, registry, TLS, trait, generic, model member or source module/file is selected.

The proposed full-family scope uses the existing styles/numbering/RPr/PPr/borders/table and Core/Native subjects. Actual admitted PPr sect_pr reaches D:11104/12195, so observer-only integration of that existing lower document.rs composite is an explicit additional scope recommendation. Do not count sectPr root-only output as its nested closure. Existing ordinary/fragment/Source entry signatures remain and pass no observer. Root must explicitly reconcile that existing-file addition and HLD impact before Source. No change to section schema admission or layout is intended.

## Full165 disposition and exact branch admission

The five public field rosters remain RPr59, PPr57, TblPr20, TrPr17 and TcPr12. Their source names/order match current prepared structs. The165 rows contain115 distinct concrete non-None owner paths, with multiple attributes sharing one root. That count is an inventory fact, not a runtime bound or automatically admitted root count. Each field has actual parser references and final writer references. moved_away deliberately has no emitter reference because it is a derived row-selection fact, T:1794/1830/3078.

The parser event variant is part of each owner. RPr ordinary modeled leaves are actual Empty branches. Its Start rtl/lang branches require their existing explicit-empty/carrier proof, while unsupported started spellings stay raw. PPr recognizes its existing Start rPr/numPr/pBdr/tabs/sectPr and listed modeled-toggle carrier branches. Started keepNext is not an Empty keepNext assignment. TblPr flat leaves use existing Empty branches and its real Start containers. TrPr started tblHeader/cantSplit/hidden retain their actual existing support, other started leaves stay raw. TcPr uses its actual parse_property_element path for both supported Empty and Start forms, including the genuine attribute-only empty tcMar rule. Never broaden a branch merely because an expanded name looks familiar.

Generated/changed output enrolls only roots actually emitted by the real typed writer/merge branch. A suppressed/default/clear branch emits no owner. For example canonical tcPr gridSpan writes only for span>1, and canonical trHeight writes hRule only inside Some(height). An unchanged selected raw replay is a different real producer: an actually projected child physically retained by that qualified replay can remain an owner even if a hypothetical canonical writer would omit it. Do not run another serializer or fabricate a missing child to test that counterfactual. Preserve the actual conservative output and label both modes explicitly.

Raw/revision/position fields are not discarded. Their rows say precisely whether they preserve a whole opaque subtree, carry attributes on an independently eligible known root, supply a conditional current typed raw leaf, or affect model selection without an XML owner. font/color/language extra attributes share their actual typed root, not separate descendants. num_ilvl_raw/num_id_raw require the actual current typed-value/scope carrier selected by write_num_pr_leaf. num_pr_extra_xml can cause a real numPr container to exist while all its unprojected children remain opaque. Typed CT_Revision wrappers in these property fields remain raw-authoritative transport, not a style semantic child projection. Do not descend their XML to mint ownership. This does not change their old serialization or the enclosing property root's independent eligibility.

All qualified valid owners promised by this map must actually receive a record. Metadata failure is pending error, never a reason to silently omit an otherwise qualified owner. Wrong QName, foreign/opaque parent, unsupported parser event, absent actual emission or unproved public source_xml is a source-supported eligibility exclusion, not a fabricated success. An expected positive that reaches one of those exclusions is a failed premise returned to INT with evidence.

## Concrete active-layer representation

Replace the representative three scalar/five table position subsets with a concrete crate-private active-layer observation, in the existing styles module. Keep the existing record cursor and small published-root geometry. Do not add a165-field certificate to every published leaf.

The proposed local observation owns one fallible Vec of rows. Each row contains a concrete family/schema-slot key, actual nested-parent row index, actual item/assignment occurrence and physical byte span or ordinal, plus selected/cleared/unproved state. A family is one of the actual RPr/PPr/TblPr/TrPr/TcPr or concrete nested producers listed in NESTED-OWNERS. RPr/PPr reuse their existing schema slot constants. Table/row/cell reuse the existing concrete writer boundary order. Border/margin slots are their actual typed members and alias assignment rules. Repeated tabs/columns/header/footer/note-reference vector items use their real item index. There is no product table from QName to eligibility.

A parser callback updates/replaces the row for an actual successful assignment. It runs after that old assignment/constructor succeeds, never as a second interpretation of XML. A writer callback opens/closes a row around that branch's real successful bytes, after positioned raw/attribute-carrier handling. An error cannot publish an unfinished proof. Each row points to the actual typed parent, so equal local names in another layer/vector entry cannot borrow membership. Any stored model pointer ends with its genuine borrow. Rows store no raw/model/registry graph.

The observation lives only for the active property layer/unit and its real nested calls. Nested calls share that one active vector and use actual parent indices, rather than allocating a fresh full-width certificate per node. Copy/rebase only actual retained rows at a real copied-buffer boundary. Before each needed Vec growth reserve under the existing new-owned-metadata policy with checked count/backing/coordinate arithmetic. Replacement of an existing slot does not append a history entry. Repeated real vector children grow in proportion to actual admitted typed items, not opaque bytes. Do not impose a new slot/input quota or claim allocator rounding/inner search is free.

After selection, flatten only actual admitted current owner ranges into the existing small StylesPublishedRoot records with their real parent and concrete role. Release the active observation before moving to the next unit. The persistent plan retains geometry/role/unit state, not whole typed values or complete per-field certificates. The current per-record attempt and phase owner still reject duplicate or wrong-view work.

Two substantive optional observer methods are sufficient interfaces: one records an actual successful parser assignment and handles that slot's replacement/clear, the other records actual completed emitter bytes and binds their cursor/span/parent. They receive the concrete schema slot from the caller's existing typed branch, not a generic name lookup. Existing reader/writer bodies remain the only parser/serializer. Additional private signature plumbing in the named existing helpers is required, with observer=None for every ordinary/Source/fragment caller. No new generic parameter, forwarding facade, visitor or public observation API is proposed.

## Shared-root and duplicate choice

Existing partial-attribute assignments are real. RFonts/color/lang, spacing/ind and trHeight can accumulate members from different physical occurrences. Requiring all final members to originate in one physical event would silently exclude otherwise valid projected replay roots. Conversely, marking every contributor would widen the exception to earlier duplicates.

The proposed governing rule is one selected physical root per non-vector semantic XML owner: use the LAST successful existing assignment event to that owner that participates in its current actual replay, not the last QName occurrence. A recognized branch that leaves the old model unchanged because it never assigns does not replace the winner. Assigning the same value again is still a real later assignment, not a no-assignment event. An actual assignment to None/clear retires that member's old selection, and the actual resulting producer decides whether any root still exists. Group members can retain older values according to the existing parser, but only the selected current root receives declaration eligibility. Earlier contributor roots remain byte-exact. No attribute is deleted or moved except a B1 redundant namespace on that chosen root.

This explicitly extends the current prototype's narrow same-occurrence height witness. It does not alter parser values, reset old group fields, normalize source or change canonical writer suppression. The actual before/after typed projection and assignment maps below must agree before this root can survive. Tests must include mixed height/hRule, partial RFonts/color/lang and spacing/ind duplicates, a later unassigned/invalid value, real clear and a later foreign peer. The expected selected event is independently declared from the actual source fixture and old parser behavior, never copied from the planner.

Intentional vectors are different: every actual emitted tab, column, header/footer/note reference and known conditional vector entry is its own owner, even when values or names repeat. Top-level style scalar snapshots keep their existing FIRST matching rank writer policy, including all eleven actual projected scalar kinds. They are not retargeted to the ordinary parser's last assignment. Existing pPr/rPr/default wrapper/property selection remains LAST qualified group. Distinct selection domains keep their actual current source functions and cannot be collapsed to one universal last-by-name rule.

## Initial ownership, capture and nested closure

Only actual emitter/qualified-replay selection can create initial membership. Enable the active observation in the already-required successful source reader used by style_property_bytes at S:2529 and its complete unchanged comparison, and in the actual selected defaults/table/conditional counterparts. Transport those source rows only through the exact selected raw branch. Generated and changed rows come from the real typed writer/merge callbacks. Existing scalar/border provenance and actual last semantic winner rules remain. A later per-unit read never promotes raw extras or earlier unselected snapshots into new initial ownership.

Capturing/namespace closure can change an opening tag. Rebase child spans only when the actual copied suffix and direct child order are proved, using the existing exact suffix transport. Use byte offsets and checked arithmetic. Do not use character indexes, hashes, source addresses, field values or equal XML as ownership. Original context and actual published parent remain separate.

NESTED-OWNERS exhausts the concrete families: attribute-only roots, nested paragraph rPr, six paragraph border slots and aliases, six table/cell border slots, four margin slots, actual tab vector items, numPr/ilvl/numId, actual section direct leaves and reference vectors, section columns/page borders/note properties and their typed direct children, plus opaque revision/raw exclusions. For permissive legacy nested readers, the observer records the actual physical typed parent/depth beside the existing assignments. An assignment reached through an opaque ancestor does not qualify that opaque path. Existing parser results, retained bytes and depth limits remain unchanged. No new payload walk is introduced.

CT_SectPr is an actual admitted PPr composite, not a future type. Its existing lower document.rs helpers provide the concrete addition: from_xml_with_prefixes_owner_bindings_and_root, parse_page_number, parse_page_borders, parse_note_properties, write_xml_role_in, CT_PageBorders and CT_NoteProperties writers. Attribute-only section members share pgSz/pgMar/etc roots. cols/col and special note references keep their real vector identities. Raw page-number unsupported children, section extra_xml/positions and sectPrChange stay opaque. The observer is passed only by the F357 active style path. No section model, layout rule, source allowance or public signature changes.

## One claimed unit, two real view readers

`.claude/scratch/F-X357-full-family-contract-20261121/ROOT-DIRECTION.md` records INT's proposed replacement for the old exactly-one-semantic-read inner bound. Keep one claimed attempt for the actual complete style/docDefaults unit. That one attempt performs one real reader when the actual view identity and effective context are identical. Otherwise it performs the existing real reader on each original and selected unit context, truthfully counting both reads and temporary whole models. Different allocations are not the same view merely because their bytes match. Preserve both actual buffers through the needed comparison and release all temporary unit models/observations before advancing.

Use separate concrete style-unit and defaults-unit functions, each returning Result<bool>. They call the existing real CT_Style/CT_DocDefaults construction bodies with optional active observations and the actual old/new root context. They do not return an allocated enum or wrap whole models in a new Box. This avoids introducing an unproved infallible Box allocation or retaining a large model per leaf. Two temporary concrete models are honest new stack/dynamic reader costs. Their actual type/stack/layout and first/late failure/drop behavior need qualification, not arithmetic claims.

Reuse success-only StylesUnitRootContext preparation separately for the two distinct actual root views, sharing only when real view/context identity proves it is the same preparation. Do not cache errors, unit models, unit results or cross-publication state. Count every additional context copy/capture/model invocation. None of that creates another unit attempt, task refill, Source credit or public role. The existing one-attempt bit still refuses a second call for the same unit.

Compare borrowed actual typed projections and real assignment-owner maps. Never use raw-metadata-sensitive CT_Style PartialEq as the cross-context oracle. Never erase metadata or mutate/normalize temporary models to force equality. Five substantive concrete property comparators cover the modeled field dispositions in ALL165-OWNER-MAP, grouping attributes by their actual root. Concrete nested comparators use the real typed fields in NESTED-OWNERS and the23-type NESTED-FIELD-PROJECTION inventory. Style header and eleven scalar values are compared through their existing typed fields, while their initial emitted membership keeps FIRST writer policy. Defaults compare their actual RPr/PPr typed projections. Raw/position/carrier-only bytes are protected separately by exact input-unit/body equality, actual parent/QName checks and the unchanged-source exclusions. Source carrier authority must still match its actual selected branch, never a number or semantic-equality substitute.

Use reader-produced keys/occurrences/physical parents to check the original certified emitter rows against actual selected-context membership. These are typed assignment records, not copied Bool/Width/Height/Top XML decoders. Unsupported metadata or a missing valid promised row cannot masquerade as semantic equality. The existing representative scalar-value decoder/certificate mechanism is superseded for this whole-unit semantic proof, not extended with a union containing every model. Keep useful lexical/range checks and actual initial provenance.

The complete unit must consume its actual bytes successfully. Old accepted unsafe/raw that cannot qualify remains conservative. Existing styles_unit_reader_error at S:1551 remains the classifier: actual IO/Xml IO stays Err, normal syntax/namespace/typed semantic unsupported errors are false. New observation reserve/coordinate failure stays planning failure, not false. Final false retires every record for the actual unit after all child/group transfer, so a later sibling cannot resurrect it. Initial certified ownership is an upper bound, fresh reading cannot enroll opaque/raw roots. This is a proposed mechanism with source/type/storage/counter qualification still pending.

## Exact M2/public API contract superseding r3

The following is the only proposed public surface. Existing public model fields, fragment signatures and unit conversions remain unchanged:

```rust
#[doc(hidden)]
pub struct StylesPublicationPlan { /* private emission and planning state */ }

impl CT_Styles {
    pub fn full_publication_plan(&self) -> Result<StylesPublicationPlan>
}

impl StylesPublicationPlan {
    pub fn conservative_xml(&self) -> &[u8]
    pub fn into_namespace_plan(
        self,
        publication: Option<Vec<u8>>,
    ) -> (Vec<u8>, Result<Vec<std::ops::Range<usize>>>)
}

pub fn validate_xml_qname(
    name: &[u8],
) -> std::result::Result<Option<&[u8]>, XmlLexicalError>
```

These are signature declarations for review, not compilable source or approved shipping items. Actual prototype S:473/2271/2275/4704 and X:340 already has this shape. The Core function belongs in existing oxml_core::xml, not the styles module. No new re-export, Python stub, WASM facade, public constructor/Clone/Default, public slot enum or error type is proposed. Doc-hidden remains public API. The r3 `Result<(Vec, ranges)>` consuming signature is superseded. Private into_namespace_parts returns selected Vec, separate planning Result and StylesPlanWork, preserving private work through low-level compaction without exposing a permit.

full_publication_plan's outer Result is the old conservative writer result. Record/metadata failure stops new recording, retains first pending failure and lets the old writer complete in its original order. conservative_xml borrows that real Vec. None consumes it with no whole-buffer clone. Some selects the actual owned root-replayed buffer. Only exact original prefix/tail/body with one actual styles-opening replacement can rebase records. Unproved, malformed or empty alternate bytes remain the actual supplied Vec with no omissions, except that a real pending error is never lost by that decline. No numeric/hash comparison substitutes for actual byte/view ownership.

The selected Vec is returned even on planning error, separately from Result<ranges>. Actual new-owned reserve refusal maps to existing OxmlError::Io(OutOfMemory), private Phase to Io(InvalidInput), Coordinates retains the current InvalidValue message, S:498. Keep their actual allocation domains, including existing formatted/backend errors. No public enum is added and no universal recoverability theorem is claimed.

Native preserves old source/cache classification, writer, root replay, mandatory actual conservative read/proof and unchanged append classifier. Main lower planning error then wins over pending Native binding/checkpoint failure. No early `?` on the planning Result may skip those old stages. After success, complete the one chosen full/append path and commit actual package/model/cache only after every applicable check. Preserve no-op and exact reuse counts. Main authored writer is distinct from proof writers. Both actual unsavable retries and all four original proof producers distinguish outer old-writer failure from unused pending planning state. Proof-only consumers drop unused metadata without normalizing or crediting phase success. Publishing consumers must inspect the separate planning Result. No pending infrastructure error becomes semantic Unserializable.

The existing fresh package constructor calls styles.to_xml().expect at N:9738. A new checked plan failure therefore reaches that existing panic boundary after its old writer stage, with no returned Document and no silent conservative fallback. This contract explicitly retains that consequence. It does not invent a fallible Document::new or a returned error through that infallible API. Its focused actual error/panic/partial-return discrimination remains pending.

## Shared QName API ownership and F355 reuse

The exact Core QName function is a promotion of the existing lexical implementation. It validates lexical QName bytes, returns a borrowed prefix or None, and does not resolve namespaces, validate a whole XML payload, select an owner or grant Source authority. Invalid UTF-8/name/colon behavior and error-allocation facts remain those of the real existing implementation. Existing strict XML validation and the F357 styles qualifier are its two current consumers. F355's proposed owner-start validation can be an additional caller after the contract/provider is adopted. Do not copy NCName/QName productions or call a private Core function from another crate.

F357 owns the single Core lexical QName export. F355 consumes that same adopted contract only after genuine F357 completion and integration, with that formal dependency reconciled at the design batch boundary. No separate provider story or checkpoint is selected. No worker may duplicate the export or satisfy the edge from a private compiled prototype. Root owns the graph, HLD and API inventory reconciliation. This choice creates no provider completion, version result or source grant.

## Local discrimination, final debt and handback

Implementation must preserve every A1-A10 row, all165 field dispositions and15 meaningful mutants. Batch local cases by actual shared XML owner, covering generated/unchanged/changed/clear/duplicate, base/default/known conditional, real nested typed parents and opaque/foreign/raw companions. Declare all field attributes when a shared owner fixture covers several fields. Preserve the distinct canonical suppression versus retained replay cases. Include grouped mixed-source attributes, repeated actual vector owners, root-length/context changes, one-reader identical view versus two-reader distinct contexts, late unit veto, reader/model/drop/capture counts, new metadata refusal, old writer/root/read/classifier priority and no partial install. A missing promised positive is a failed case, not a safe-skip success. Do not infer runtime from this map.

B1/B3/M1/refinement7 and Source/Field boundaries remain. All four proof owners/two retries, fresh constructor, rich numbering discovery/full styles publication, ordinary/template/no-op/full/append/cache/repeat, original-source immutability, foreign/generated/sticky refusal and actual callback records remain required local consumers. Historical seven coupled schedules remain finite evidence only. The new governing inner-read choice changes expected real work and needs separate source assessment and focused count/semantic qualification before those new claims. Old exact-one-read evidence remains historical, never relabeled as this proposal's result.

F342's genuine integrated provider remains required ancestry. Formal current claim Base, unique semantic RED/GREEN, exact behavior delta/commit, affected strict/scoped checks and independent microscope remain worker duties. B4 full49 XML/render comparison, all complete suites/oracles and sprint risk union run once on the final integrated source under WORKFLOW. Preserve deterministic fonts, immutable49, all15 compiling semantic mutants/restoration, Word16.115/F322/F320/F329, SDK/schema, installed bindings, CLI/WASM, package/dry-run/size, final F286 quiet NativeAll/PythonAll/RSS/timing, permitted hosted CI, three-host SemVer/F321 and full verify/sprint-review/close. No ratio, memory bound, allocation-free claim, full coverage or approval is earned by this authoring phase.

The governing proposal has received clean independent contract assessment: every165 field has a disposition and concrete current source references, nested scopes and the grouped/read/API choices are explicit. Rust/source/type/storage feasibility and all implementations/tests remain pending. This design adoption supplies no source installation, compiler/test result or formal implementation completion.


## Current QName provider recommendation, Q-S961-INT-412

INT registers Q412 under S96.1 F-X357 and adopts sole-plan-reconciliation-pass1 N1. The new governing preface keeps F357 as the sole Core QName export owner, while its copied detail still recommends a separate provider. Replace only that stale detailed recommendation with the selected F357-owned route. Preserve genuine provider completion and integrated ancestry for F355, batch graph reconciliation, no duplicate export and all source/API/formal limits. Preserve the original reconciliation packet and ended review. NextQ413.


## Governing source alias definitions, Q-S961-INT-413

INT registers Q413 under S96.1 F-X357 and adopts sole-plan-reconciliation-pass1 N2. The copied current detailed contract omitted its source alias definitions and used an unqualified ROOT-DIRECTION reference. Add the exact source key and original/corrected supporting packet paths beside the governing section, and fully qualify that direction reference. Preserve all165 fields, nested work lists, algorithm, source/runtime identities and final debt. Independently assess both metadata corrections without source or runtime reruns. NextQ414.

## Formal design approval, 2026-11-24

INT approves the unchanged current full-family governing contract after reading its complete active mechanism, retained A1-A10/consumer/test/HLD/risk obligations and all three ended full-family pass1, corrected pass2 and sole-plan reconciliation pass2 reports. Exact prior soleplan c4522ba1b9166f3eccaa873916e1afbf59106bea16f8f94475a396ac5f82cc3d matches the independently assessed ready contract. Q410/Q412/Q413 corrections remain adopted, with their original history preserved. Approval selects the explicit producer-declaration exception, all165 field/23 nested-family work lists, actual assignment/emission observations, one claimed attempt with one or two genuine view readers, selected-Vec plus separate planning Result API and existing Core QName export. The existing lower document.rs sectPr observer integration and four-file HLD impact are included. No old prototype is relabeled as implemented all-family coverage.

F342 is the completed provider and must be a freshly verified integrated ancestor of the actual claim Base. F357 owns the QName export. Q792 records F355 as its consumer and adds that existing intended dependency to F355's formal fields, without approving F355 or granting API availability. F355 still requires actual completed integrated F357 before use. No separate export story or duplicate implementation is selected.

This is formal design approval only. Source/type/storage/reader-count/error/drop feasibility, actual worker RED/GREEN, all15 meaningful compiling semantic mutants/restoration, HLD updates, scoped gates and independent implementation microscope remain required. Preserve every Source/Field/no-quota/old-error/public-constructor boundary and all named final49/Word/schema/installed/resource/CI/SemVer/F321/F286/sprint riders. The remaining sprint draft-design barrier still forbids product implementation. No claim, source installation, LOCAL, integration, AS_BUILT or tracker completion follows. Required post-status policy and cheap metadata checks follow.

Required post-F357-approval policy completed on2026-11-24:256 tests in55.894s,2 skipped,7 environment errors,0 assertion failures, exit1. Actual process-inspection permission and network DNS restrictions keep the required gate unpassed. Logs/classification are retained in .claude/scratch/S96.1-restart-20261116-1/F357-DESIGN-APPROVAL-20261124. No broader process access, skipped acceptance or product repair is selected. This does not create a green policy result, provider completion or claim authority.

F357 approval and Q792 dependency metadata are independently assessed with0 defects,0 smells,0 nitpicks. Root fully read .claude/reviews/F-X357-design-approval-and-q792-metadata-pass-1.md SHA256 8646ce343d619070b6a074edd650133fb8871f688917562d5138efec8d2de9b1 and adopts only that bounded consistency result. F357 is design-approved and unclaimed. F355 remains draft and depends on F342/F357, with genuine completed integrated F357 required before QName API use. All substantive A/field/nested/reader/API/error/Source/local/final requirements remain. Required policy is unpassed: actual exit1/256 tests/7 environment errors/2 skips/0 assertion failures. No broader access, waived gate, implementation, LOCAL, integration or global draft clearance follows. Formal112 states are42 completed,28 reviewed,21 approved,12 draft,6 pending,2 running,1 blocked, with70 integrations. NextQ793.


### Q-S961-INT-1185, Make the first styles baseline decide its fragment and observer premises

Register this S96.1 test-oracle gap under F-X357 before its first compiler or body run. The frozen tests-only source2 packet eaeffc47 adds representative old-public-API cases. At worker crates/rdocx-oxml/src/styles.rs:3838 the conservative fragment declaration observation is printed but never asserted, so a global compaction could pass that premise. At crates/rdocx/src/document.rs:106082 the Native append observation is read and its qualified count is tested, but its explicit invalid or unfinished flag is not required false. No runtime failure or product defect is claimed by this static review.

Keep the baseline finite and tests-only. Require the actual conservative fragment namespace observation in each existing family case, and require the actual append observer to be valid before using its counts. Preserve every original deciding full-publication, duplicate-selection, opaque, Native value, append, save/reopen and repeat assertion. Do not change product code, suppress a failed premise, claim full fragment byte compatibility or enlarge this representative batch into all165/23 qualification. Preserve source2 and its original exact inverse proof. Seal a separate tests-only successor with complete Base removal/inverse and actual source/configuration pins, then run the same eleven proposed baseline commands under the single Rust lane. Actual setup/premise failures remain distinct from semantic RED. INT adopts this bounded test correction without a user question.


### Q-S961-INT-1186, Preserve actual baseline child outcomes on exceptional exits

Register this static S96.1 execution-readiness finding under F-X357 before running its baseline. Source3 RUNNER.py child opens the raw streams, starts Popen and calls wait without a child-local exception/finally path. The outer handler can seal a fatal result while a started child has no durable receipt or actual wait after an exception. Its final results also omit an explicit unvisited-stage record and complete result manifest. This is a launcher gap, not a product or native-test failure.

Preserve source3 and all frozen test/product images. Correct only the ignored baseline controller and own adopted plan metadata. Write an intent before spawn, retain started/waited/actual exit, and always wait any actually started child on the exception path before saving raw identities, POST guards and its receipt. Preserve both original and later guard/finalization errors. Emit the exact remaining planned stages and seal the completed evidence manifest after final result truth, including failed setup and partial execution. No fallback artifact, retry, test/source change or synthetic semantic credit is selected. Keep the same eleven commands, pinned toolchain, two actual package artifacts, fresh exclusive target and single Rust lane. INT adopts this bounded readiness correction without a user question. Root will inspect the corrected controller before the first execution grant.


### Q-S961-INT-1188, Match baseline fixtures to actual fragment producers and append eligibility

Register the two actual S96.1 baseline test-premise failures under F-X357. Root executed all eleven source4 commands with exact229 source/configuration guards and two current compiler artifacts. Manifest95905dddcd1e1b750b0d20fa9ecfad98801a2505f710655f0059d3728979d369 authenticates81 payloads. LIB and five catalogues pass, all five bodies exit101. Independent runtime reviewa1c88e47f475b2c671ea469227655419ec73655009aab8d9146da74fa0fe68c9 separates genuine namespace RED from the two unqualified premises. No product implementation or all-five semantic RED is claimed.

The universal conservative-fragment namespace assertion introduced by Q1185 is too broad. BODY1 reaches six real run/paragraph/table omission failures, then rejects an already namespace-free canonical base row fragment at styles.rs:3839. CT_TrPr::write_xml_role_in at table.rs:1771 legitimately emits that canonical root without replaying its old declaration. Cell canonical and unchanged conditional replay are also distinct real producers. Preserve this old fragment behavior. Replace the universal premise with independently specified producer-specific fragment expectations, including exact old bytes for the controlled canonical row/cell fixtures and actual retained source snapshot bytes for their unchanged replay counterparts. Retain literal input property custody on those retained routes and declare expected namespace presence from the actual producer, not a QName-only rule or a second serializer. Keep the desired full-publication declaration count and every original semantic/opaque predicate. Full fragment compatibility and all165/23 coverage remain separate required work.

BODY5 qualifies its full-edit241 value, saved/reopened stability and actual full namespace2-versus1 RED, then its append expectation fails at document.rs:106084. The actual valid observation is attempted1, qualified0, declined1. The fixture root at106067 binds only w. appended_styles_source_ranges at3093 requires both actual w and r bindings, so decline is correct. Use the exact existing admitted root context, including STYLE_APPEND_R, or a genuinely established existing positive source such as style_append_source at67042. Verify the full actual append classifier and size/old-prefix domain through its real observation rather than assuming the added binding alone proves eligibility. Preserve the source prefix, original241/full/append/cache/reopen controls, valid-observer assertion and original refusal policy. No classifier or product change is selected.

Retain source4 and all81 actual payloads. BODY2 duplicate-owner RED, BODY3 three nested RED cases with preserved opaque peers and an already-correct border control, BODY4 scalar-FIRST/grouped-LAST RED, six BODY1 rows and the Native full-edit RED remain their actual epochs. Remaining BODY1 producer rows and Native append acceptance are unvisited. Correct only the two test functions and own plan metadata, freeze the successor with complete Base inverse and unchanged production/other-case applicability, then one shared compiler invocation with only the two affected catalogue/body pairs. No redundant replay of the three unchanged old-source RED bodies. Report any further failed premise before correction. INT adopts this bounded correction without a user question.


### Q-S961-INT-1190, Route the styles observer through the existing scoped property readers

Register this S96.1 current-source plumbing scope gap under F-X357. The approved all165/23 mechanism requires observation in the SAME actual successful property readers. Current numbering.rs:1490 and1550 own parse_scoped_ppr_with_observation and parse_scoped_rpr_with_observation, with current_property_root_owner at1463 and lower reader calls at1504 and1573. Styles and nested paragraph rPr already use those real scoped readers. The previous explicit eight-file lease excluded numbering.rs, which would force duplicate decoder/root policy or ambient state instead of the approved direct plumbing.

INT extends F-X357 ownership to this ninth EXISTING file only for the named scoped property-reader observer arguments, their private forwarding paths and necessary ordinary callsite None values. Keep the same actual decoder, root ownership checks, namespace rules, ordering, error priority and one/two-reader accounting. Preserve existing public entry signatures, numbering models, overlays, selection, writers and ordinary/fragment/Source behavior. No model field, new module/file, generic, trait, TLS, registry, Source role or quota is selected. Do not use this scope addition for unrelated numbering changes.

Update the sole plan, existing progress/owned-source census and HLD03/04/10/14 current intent as appropriate. Derive exact hunks from the claimed Base and preserve complete before/after and ordinary-None controls for the final independent implementation review. All165 fields,23 nested families, actual assignment/emission ownership, M1/M2 and Native error closure, all15 meaningful mutations and final gates remain unchanged. INT adopts this necessary narrow existing-reader plumbing without a user question.


### Q-S961-INT-1192, Complete the table assignment observer arguments

Register this S96.1 implementation compile finding under F-X357. Actual callbacks check child2300 exits101 with all229 source/configuration guards exact. The preserved callbacks1 source at table.rs:1332,1939,2369 calls StylesLayerObservation::assigned with five arguments after styles.rs:250 adds the sixth selected boolean. The compiler reports three E0061 errors before Native qualification. No successful Native type check or body result follows.

INT adopts supplying the actual selected=true value only at these genuine direct successful typed Table, Row and Cell assignment branches. Preserve actual decode order, failure behavior, slot and parent/occurrence coordinates, ordinary None paths and every existing assignment. Retain source packet98545d07 and complete failed runtime before correction. An affected type-check retry needs the normal explicit compiler-lane grant. Whole165/23 implementation, writer transport, proof closure and final qualification remain pending. No formal status change.

### Q-S961-INT-1193, Remove redundant parentheses from the tab projection predicate

Register this S96.1 implementation warning under F-X357. The same actual child2300 reports unused_parens at preserved styles.rs:601 around the complete tab-vector length and pairwise borrowed typed predicate. This is an observed warning, not strict lint success.

INT adopts removing only the redundant outer parentheses while preserving the length check, paired traversal, typed comparator and evaluation order. Do not suppress the warning or alter the predicate. Keep the original source and diagnostic and qualify the actual successor with the affected type check. Final strict lint and feature acceptance remain pending. No formal status change.


### Q-S961-INT-1196, Borrow boxed cell properties at their concrete type

Register this S96.1 implementation compile finding under F-X357. Actual nested-reader check child81847 exits101, with all229 source/configuration guards exact and runtime manifest8da57d2565b8d8be460064fc6abafbba07be8117dc07767e39a771f2ad9e735b preserving nine payloads. E0308 at styles.rs:924 shows the whole-style table-cell predicate supplies Option<&Box<CT_TcPr>> where its existing concrete predicate requires Option<&CT_TcPr>. No successful newer Native type check or body is earned.

INT adopts as_deref on both existing boxed operands, preserving their real borrowed values, absence behavior, evaluation order and concrete comparator. Add no clone, trait, generic, allocation or equality relaxation. Preserve the failed source/runtime and include this narrow repair in the next affected type-check freeze. All complete unit, emission,165/23, strict and final qualification remains pending. No formal status change.

### Q-S961-INT-1197, Record the successful started page-border assignment

Register this S96.1 implementation observation defect under F-X357. The same actual check reports unused actual_slot at lower document.rs:12355. At12366 the recognized nonempty page-border branch successfully stores the decoded edge but omits styles_slot=Some(actual_slot). Its real callback consumer at12386 consequently misses this assignment. The existing self-closing branch at12298 already records its actual completed slot. This is a source-supported callback gap, not an observed published namespace corruption. Namespace omission is not yet enabled.

INT adopts recording the actual slot immediately after the existing successful started-edge assignment. Preserve capture, namespace scope, decoder/model values, duplicate checks and all old errors before that point. Do not silence the warning, record a failed decode, infer success from a QName or alter ordinary None behavior. Retain the failed epoch and qualify the corrected source in the next affected type check and eventual actual family coverage. Remaining emitter/unit proof,165/23 tests, mutations, review and final gates remain pending. No formal status change.


### Q-S961-INT-1199, Transport RPr projection coordinates through bounded numeric scratch

Register this S96.1 implementation transport seam under F-X357. Existing parse_style_rpr at canonical styles.rs:903 builds its already-required RPr projection, converting actual admitted started scalar leaves to Empty before the real scoped reader. That reader reports projection coordinates, while selected unchanged replay copies original raw bytes. Exact copied-suffix transport alone cannot map length-changing inner projection. The existing producer loop owns the actual child boundaries and output positions. No new decoder or QName eligibility policy is needed.

INT selects a temporary checked numeric projection-copy transcript emitted by that SAME existing projection loop: coalesced byte-identical copied segments and complete original/projected span pairs for its actual transformed direct leaves. A whole transformed leaf maps only through its exact recorded complete span. Descendant/subranges map only through proved copied segments with checked offsets and real parent/view identity. Unproved ranges supply no membership. Do not infer ranges from typed values, hashes, addresses or matching counts, repeat QName admission, add a second semantic row ledger or retain assignment history.

This is a concrete interpretation of governing plan1419/M1 scratch and1439-1443 active-layer rules. Keep exactly one active semantic family/schema/parent/assignment row Vec. Separate numeric copy-transport scratch contains no model/value/eligibility certificates, belongs only to this one captured projection/real reader, and is released immediately after rebasing. Ordinary None callers keep their existing child Vec layout and allocate none of this new scratch. Every new scratch growth and coordinate/count calculation uses existing checked/fallible metadata rules, with no quota or allowance increase.

If scratch fails, retain the first pending metadata failure, invalidate incomplete affected membership and continue the unchanged old projection and mandatory reader. Preserve every old decoder/writer error before the pending failure. Do not silently omit an eligible owner, skip the reader, change output or return a new metadata error early. Persist only successfully emitted geometry after actual selected-copy/writer success. Add real transformed-leaf, unchanged nested-copy, partial-group/foreign/opaque, replacement/clear, error-order and lifetime controls in the existing carrier. This grants bounded normal implementation within the approved scope, not a new public API or completed proof. All165/23, unit qualification, mutations and final gates remain due.

### Q-S961-INT-1201, Seal startup membership failures in the execution record

Register this S96.1 finding under F-X357. The preserved native3 prep1 RUNNER.before.py:52 performs live Git membership setup before the controller try/finally. A startup membership failure could therefore escape final evidence sealing. No product or test failure was observed from this readiness gap.

INT adopts the already preserved prep2 correction: initialize the membership sentinel and move the same membership query and assertions into the existing sealed setup. Preserve false-grant rejection before execution, the original packet and all source, configuration, artifact and eleven-command requirements. This controller-only correction grants no product acceptance and requires no extra confirmation review.

### Q-S961-INT-1203, Pass ordinary completion absence to the existing style test reader

Register this S96.1 finding under F-X357. Actual native3 LIB child78700 exits101 with E0061 at styles.rs:3825. The existing ordinary styles-part reader call to CT_Style::from_xml_with_prefixes omits the newly required completion argument. All229 source and configuration guards remain exact. Runtime manifest39db307d preserves thirteen payloads, no executable is produced and all ten catalogues and bodies remain unvisited.

INT adopts adding only None as the actual ordinary completion argument to that existing caller. Preserve reader operands, test expectations and the complete failed source and runtime. Freeze the successor before the affected eleven-command test batch. This compile correction earns no test result or full feature acceptance. No formal status change.

### Q-S961-INT-1213, Observe the real retained-tabs producer without changing numbering policy

Register this S96.1 source-scope finding under F-X357. Actual numbering.rs merge_tabs_source_in:2384 and write_tabs_snapshot:2451 emit retained PPr tab vectors, with the already required CT_Tabs reader at2390 and actual prefix/repeated-property transport at2433-2448. The full23-family contract needs observations at these real successful producers. Q1190 currently limits this file to reader forwarding and excludes writers. A fresh post-output parse would not establish initial producer membership.

INT selects a narrow exception for optional existing F357 observer forwarding, actual successful tab producer completion and proved copied/rewritten range transport in those existing seams. Keep ordinary None, model values, occurrence overlays, forced selection, namespace prefix/output behavior and old writer/reader errors unchanged. Add no general numbering policy, new public API, generic observation framework, Source credit, post-hoc reader, quota, file or semantic ledger. Existing nine-file ownership and HLD03/04/10/14 remain. Obtain independent closure of the concrete callback/copy transport contract before editing these writer branches. Other approved PPr/table/unit implementation may continue while this bounded review runs. Actual source tests, all165/23, clear/error/lifetime coverage and full gates remain due. No formal status change.

### Q1213 independent closure and writer-scope adoption

Independent contract passa9fb31b8 reaches zero defects, smells and nitpicks for the bounded writer exception. INT adopts it now. Use the existing same-reader CT_Tabs observation callable and actual successful unchanged-copy, snapshot, prefix-rewrite and occurrence-merge producer boundaries. Extend only necessary private optional forwarding and transport through the tabs invocation. Shared prefix/merge helpers keep all other property consumers at None. Explicitly forward the actual F357 context through the real PPr writer, since current PropertyReplayContext has no implicit styles observer.

Preserve both ordinary and FieldXmlEmission paths, exact source/overlay/forced-occurrence/model/output behavior and old read/write/error order. No post-output scanner, new reader, ambient state, Source credit, generic framework, allowance or semantic ledger is authorized. Commit metadata only after the real write/copy, using checked positions and actual parent/generation. New metadata failures stay pending while old required operations continue, without retiring genuine old errors. Require zero/one/many, unchanged/edited/forced/empty, alias/opaque/unsupported-spelling, clear and actual failure controls in existing carriers. Current nine-file source lease and HLD list remain. All full family, unit, B1, mutation, microscope/scoped and final obligations remain due.

### Q1223 concrete typed numbering leaf observation proposal

Root registered Q-S961-INT-1223 at canonical3aea1535. This section proposes the narrow private completion hook selected there. It does not authorize a writer edit before independent closure. The current nine-file source lease otherwise continues. Existing successful Native9 and all earlier immutable source/runtime packets retain their original applicability limits.

The actual call chain is paragraph_properties.rs write_num_pr_leaf through write_num_pr_transformed_leaf to numbering.rs write_typed_leaf_raw_in. Only the two actual PPr callers for num_ilvl_raw and num_id_raw supply an observation. Their existing current Option<u32> supplies expected typed value, with Numbering slot0 ilvl and slot1 numId. Other numbering callers, ordinary publication, Source and unrelated FieldXmlEmission operations pass None. Existing public signatures stay unchanged by retaining the existing entry as a None wrapper around a private observed entry in the same file.

Use one concrete private StylesNumberingLeafObservation borrowing the existing StylesLayerObservation and actual counted output Cell<usize>, with slot:u8, current:Option<u32> and borrowed actual emitted numPr namespace bindings. It carries only the pending current root start/end geometry and qualification boolean until the real writer completes. It creates no row Vec, persistent semantic certificate, value cache or Source authority. The two PPr callers construct it only while their genuine Numbering parent is active. Derive the parent bindings from the actual selected numPr start and its existing decoded extra attributes plus the genuine emitted parent context, before that start is consumed. Do not derive namespace authority from the public raw tuple's prefix hints or original Option<u32>. The fixed publication Word binding must be an actual emitted parent fact. Local declarations override inherited declarations, including default namespaces and shadowing. Ambiguous, unsupported or unproved binding facts produce no owner.

Add a private observed counterpart of write_typed_leaf_raw_in with one optional mutable concrete observation operand. Keep validate_typed_leaf_prefixes first and the same real Reader/event loop. Thread the optional observation only into the existing typed_leaf_start_in selection. Its existing attribute decoder must retain the facts from its already-required attribute pass: actual emitted root QName, decoded namespace declarations, selected val QName and selected current decimal. The returned FieldXmlStart remains the exact old producer. Consult its actual element before the same write, without another attribute decoder or post-output reader. Qualification requires the actual root's expanded Word QName to be the supplied ilvl or numId, exactly one actually emitted Word val selected by the old producer, and its actual selected numeric value equal to the supplied Some current u32. Reuse the existing itoa decimal and actual selection facts, rather than decoding it again solely for metadata. A root named val, a same-local foreign root, an unbound or shadowed alias, an unproved parent context and current None cannot acquire membership. Existing extra attributes and nested opaque payload remain output unchanged and are not independently enrolled.

For an Empty root, publish its numeric range only after the existing real write succeeds. For a Start root, retain only the current numeric opening and qualification until that exact root's real matching End write succeeds, then publish the whole completed root. A missing close, unsupported envelope or trailing sibling never expands that range or becomes ownership. Existing old writer validation, output and Result are unchanged. Additional bytes outside the completed first root remain opaque. In the direct counted PPr path use actual cursor endpoints. In the existing scoped produced-buffer path use a local counted cursor and hold completion pending through the existing root-scope checks, raw checks and prepaid transport. Rebase the exact local completed range with checked addition only after the actual outer write_all succeeds. An outer failure commits no row. The ordinary prepared Vec and FieldXmlEmission path remain unchanged when observation is None.

Preserve all current branch distinctions. Same original/current Some plus plain raw rewrites the decimal through the real typed writer. Same value plus nonplain raw keeps the existing context.write_raw branch. For that raw-copy branch extend the already-required num_pr_leaf_is_plain root probe to optionally retain its actual decoded root/val/namespace facts during the same probe. No second reader is added. Only a genuine matching current typed leaf may be staged, and membership commits after the unchanged successful context.write_raw with actual output coordinates. Same None remains unowned. Changed None with plain raw still returns without output. Changed nonplain raw still reaches the existing typed writer with None and preserves the old retained output while remaining unowned. No branch is replaced by a new writer for the sake of observation.

All new observation reserves and coordinate arithmetic are fallible through the existing layer pending-error channel. A metadata error retires incomplete observation and records only the first pending error, while the unchanged required validation, decoder, writes, checks and transport continue. Any real reader, decoder or writer error returns in its old order and dominates pending metadata failure. No metadata Err is returned early from a root callback, no retry is added, and a successful old operation with pending metadata eventually returns the planning error through the existing plan Result. None performs no new observation allocation or decoder work.

The affected existing-module control will cover actual ilvl and numId plain rewrites, unchanged nonplain copies, changed nonplain typed emission, current None clear and retained-None output, lexical numeric equality, inherited and local Word aliases, local shadow/foreign and wrong-local roots, actual emitted val selection, extra opaque attributes/children, completed Start and Empty ranges, and direct versus buffered outer-copy rebasing. Controls must independently assert actual QName, current typed value, selected slot, exact emitted range and unchanged ordinary bytes. Add missing-close/extra-sibling confinement, unsuccessful outer-copy/no-commit and old writer-error versus pending metadata priority controls using existing concrete error carriers. Invalid or unsupported cases retain old bytes/Result and cannot become members merely because full-unit decoding later succeeds. Full165/23, unit read/drop controls, B1, Native closure,15 meaningful mutants and final verification remain due.


#### Q1228 concrete closure for the unchanged nonplain copy

Independent Q1223 pass1 report631783f6 identifies the missing actual value and complete first-root evidence in the old boolean probe. Root registers Q1228 and selects the following observed-only continuation. This clause supersedes any implication above that the old probe already decodes a numeric value or consumes the complete root. Writer scope remains proposed until independent pass2 closes it.

Keep num_pr_leaf_is_plain as the ordinary None wrapper returning its original Result<bool>. Add a private observed counterpart taking the same raw and prefix operands plus the optional concrete observation. It creates the same single Reader and reaches the same first Start or Empty root. Preserve the exact old typed_leaf_requires_raw attribute traversal and original boolean at that point. Extend that existing attribute traversal with an optional fact sink, rather than invoking typed_leaf_value or starting a second attribute traversal. The sink decodes the actual val and namespace declaration values from those same actual attributes, retains the root QName and records actual val count. The old plain decision still depends only on its old has_content, name counts and unmodelled-attribute facts. The unchanged-copy value proof requires exactly one actual Word val decoding to the supplied current Some(u32), with the actual root and attribute resolved in the explicitly supplied genuine emitted parent scope plus actual local declarations. The public original/current tuple alone never supplies that proof.

Only Some observation continues the SAME Reader after preserving that original boolean. Empty records its actual first event opening/end positions. Start retains its actual opening offset/name and follows the same event stream with checked nesting depth until the matching first-root End, recording the actual successful endpoint. No model constructor, second parser, copied decoder, synthetic writer or output parse is introduced. The continuation permits only XML whitespace, comments and processing instructions before/after the one complete root. A second root, nontrivia tail, malformed/unclosed root, unsupported namespace or mismatched numeric value leaves this copy unowned. Descendant events remain opaque payload and receive no new assignment rows. The proposed range is the exact completed first root, excluding external trivia and all other bytes. Matching End and all finite offset/depth arithmetic must be proved, never inferred from raw.len or current value.

A required old attribute/reader error encountered before the original boolean remains the same immediate old error. A later observation-only decoder/reader failure cannot replace that boolean or preempt context.write_raw. Ordinary invalid syntax, unsupported namespace/value or incomplete envelope declines membership. New numeric coordinate/depth overflow or fallible metadata reserve records only the first pending planning error. The real old raw copy still executes with its original operands and unchanged checks, bytes and Result. A real context or outer writer error wins. After old success the pending planning error is returned through the existing plan Result. There is no additional continuation, attribute decode, allocation or error when observation is None, and the old current None short-circuit stays unobserved/unowned.

A proposed root range is numeric pending observation only, not an installed layer row. Direct output rebases its actual input-root interval onto the actual counted raw-copy start only after context.write_raw succeeds. If that context stages a prepared buffer, retain local offsets through the actual root/raw/prepaid checks and commit only after the final outer write succeeds, with checked local-to-outer translation. No partial root or failed copy installs a membership row. Separate actual controls must show both actual attribute facts and exact completed range for unchanged nonplain Start/Empty, aliases and local shadows, numeric lexical variants, missing close, extra root/nontrivia tail and permitted trivia. Writer-error and observation-failure controls assert unchanged output/first Result plus no row commit. These controls supplement the previously listed transformed-branch and full-unit tests, without claiming current execution.

### Q1223 and Q1228 independent closure and writer-scope adoption

Independent typed-leaf contract pass2 reportb9092598 reaches zero defects, smells and nitpicks for final worker plane165b799. INT adopts its exact Q1223 proposal and Q1228 same-reader correction, preserved in the sole canonical plan. Proposal-only labels are superseded by this adoption. Q1228's contract blocker is closed, with actual implementation and qualification still pending.

The existing nine-file source lease now includes only the specified optional typed numbering leaf observation and necessary private PPr forwarding, two actual PPr callers and other consumers None. Preserve original bool/None behavior, mandatory decode/validation/write errors and ordering, observed-only actual facts/root completion/trivia/tail qualification, pending metadata errors, first-root positions and successful local-to-outer copy commit. No copied decoder, second reader/model parse, ambient state, Source role/credit/quota, public API or module is approved. Continue the coherent remaining unit/producer implementation with B1 still disabled until its proof closes. No compiler grant is added while F385 holds the next lane. Full165/23, meaningful mutants, independent microscope, HLD/scoped and final gates remain due. No formal status change.

### Q1239 independent closure and visibility-only adoption

Independent contract pass1 report683df4c0 reaches zero defects, smells and nitpicks for the existing allocation-free lookup and explicit captured-snapshot borrow. INT adopts the single pub(crate) visibility hunk on text.rs namespace_for_parts, with its body unchanged. This is the only authorized addition to the ten-file source lease. No other text.rs behavior/API/TLS/read/state change is granted. Preserve exact prefix and actual local/parent precedence, and never give an unprefixed attribute default namespace authority. All caller-snapshot/leaf-local scope, old errors, metadata failure and Source limits remain. Implementation and actual hook qualification are still due.

### Q1239 captured-frame handle clarification

The actual required numPr scope contains already-decoded namespace facts. emitted_bindings returns an Rc handle, not a new decoded frame. Reuse one explicit caller handle for the existing scoped check and leaf observer. Metadata-only Publication may obtain that handle to its already-existing actual numPr frame when the old check needed none, with the small reference cost disclosed. No new emitted_binding_scope frame, namespace decode, hook-internal ambient lookup or vector is authorized. Ordinary None nonscoped and existing scoped capture behavior remains unchanged, and absent appropriate frame/role declines metadata. The method visibility/body and attribute namespace limits remain exact.


### Q1253 proposed selected cached-table one-reader amendment

This is a concrete proposed amendment for independent contract review,not product implementation approval. Root registers Q1253 after the actual cached table branch is found to perform only public table_properties_original/current equality and a raw write. It has no required semantic producer reader today. Calling the existing parser there is a NEW actual styles-domain read. This amendment expressly counts it and does not call it observer forwarding,Source admission or free work. Accepted Q1249 attempt2 source/runtime67 and independentdec718c6 remain immutable.

#### Exact selected operation and borrowed inputs

Only CT_Style::write_xml_with_styles with Some active observation,Some table_properties,and its actual preserved_matches branch may use this producer. Keep the old equality solely as the existing branch selector,not authority. Borrow that branch's actual table_properties_xml byte slice and current CT_TblPr. Missing or empty raw emits its unchanged old bytes and receives no table ownership. Ordinary None performs the existing raw write only,with no new reader,context preparation,model or observation allocation. Changed cache inequality keeps the existing actual typed writer branch. No public model field,public API,Source role or lease expansion is proposed.

Supply the actual publication and current style opening headers as borrowed BytesStart values. The full-publication caller retains its already constructed styles_start by passing Event::Start(styles_start.borrow()) rather than consuming it,then passes Some(&styles_start) through the existing private Style writer. The observed Style writer similarly writes its already constructed e by borrow and retains that same header until this table branch ends. The ordinary None branch consumes its original header at its old point. No header clone,new namespace-snapshot getter or ambient lookup is added. Existing declarations are not decoded into a new independent metadata vector. The existing word_prefixes_at preparation derives its normal namespace context successively from the actual publication header,actual style header and actual cached root. Local/default/shadow/encoded bindings keep that existing policy. No hardcoded implicit-w assumption substitutes for an actual header. An observed call lacking this genuine publication header declines the optional table observation. The lifetime extension of the two actual header buffers and existing parser context allocation is real observed-path cost. No second semantic row vector or persistent namespace cache is introduced.

The concrete private plumbing is an optional borrowed publication header argument on CT_Style::write_xml_with_styles. Actual consumers are CT_Style::to_xml with None and CT_Styles::full_publication_plan with Some(actual styles_start). CT_DocDefaults remains unchanged. The exact cached helper inputs are raw:&[u8],current:&CT_TblPr,the two actual header borrows,actual successful copy start/end positions,and &mut StylesLayerObservation. The cached helper is concrete and private in existing styles.rs,with no new generic,trait,module or file.

#### One genuine existing parser and full completion

After the old raw write succeeds,use the existing parse_style_table_properties_observed body with its SAME Reader<&[u8]>,existing event/buffer/namespace handling and CT_TblPr::from_xml_with_styles_observation. Add a private optional completion output to that existing helper,with None at every current model-construction,conditional and unit-reader callsite. Only the new cached producer supplies Some. The completion is Option<Range<usize>> for the actual one root,excluding permitted surrounding whitespace/comments/processing instructions. It is not a model or value certificate.

In that observed completion mode,the first nontrivia event must be the actual Word-expanded tblPr root,qualified from the actual header/root context and existing QName validator. Reject a foreign/wrong root,DOCTYPE/declaration,payload before the root,second root,nontrivia tail,malformed/unbalanced input or missing complete end as an eligibility refusal. Do not scan through an opaque first root to discover a later tblPr. Normal None mode preserves its existing permissive search/return behavior exactly. All existing leaf event variants and table/border/margin assignments remain their real old parser branches. There is no QName-to-ownership decoder or allowance for a formerly unsupported leaf.

A Start root calls the existing real CT_TblPr reader once. Add only a private optional completed-end sink to that reader,receiving the actual expected qualified root name and recording reader.buffer_position at its existing real matching End branch. None at all three current CT_TblPr callers preserves old behavior. Eof or a nonmatching root end cannot complete the new proof. The same outer Reader then consumes only permitted trivia to actual EOF. For an actual Empty Word tblPr root,the ordinary existing empty-container/default-model policy supplies CT_TblPr::default with no children and its actual event range. This is explicit empty-root handling,not a fabricated child or a second model read. No reader/model is invoked on a hypothetical canonical serialization.

Compare the one actual parsed CT_TblPr to the borrowed current properties through existing styles_projection_tbl_pr,including its seventeen typed semantic fields and concrete nested border/margin/position/width/shading/look projections. The full twenty-field roster also includes change,revision_xml and extra_xml,which remain raw-authoritative and unowned under the existing inventory disposition,with their literal bytes protected by the actual unchanged copy. Never use public original-cache equality,raw equality,hashes,addresses or a successful model read alone as initial authority. Require the actual selected branch,actual complete Word root,real typed assignments,complete typed correspondence and unchanged successful exact raw copy. Unknown/revision/raw children remain unowned. Their bytes are preserved by the actual old copy,not normalized or erased.

#### Quarantine, error priority and commit

The mandatory old raw write executes FIRST. Capture its actual counted start before that existing write and end after success. An actual write error returns exactly as before and prevents the new parser/context operation entirely. Do not stage ownership before this write. Only after success may the new producer prepare context and read. The parsed model and temporary parser context are dropped before advancing to the next style child. No parsed model,result or error is installed in table_properties_original,Native proof caches or any later publication state.

Actual assignments use the SAME active row Vec under the actual selected StyleProperty22/Table root and generation,with the old LAST-successful group/item/parent rules. They remain nonemitted pending rows until full completion and typed correspondence pass. On refusal retire only this attempted table subtree and wrapper without promoting raw or clearing unrelated authority. If existing observer machinery conservatively vetoes the unit,preserve that veto rather than resetting it. New metadata reserve/coordinate failure stays in the existing first-pending planning channel while all remaining old writer operations continue. Semantic/syntax/namespace unsupported outcomes are eligibility false and do not change the already written old bytes or return an old conservative-writer error.

Reader<&[u8]> adds no external IO operation. If an existing in-memory helper nevertheless returns OxmlError::Io,retain its actual ErrorKind in a narrow ReaderIo(ErrorKind) case of the existing private StylesPlanFailure,then return it only through the existing separate plan Result. This is a new observation failure,not Native Unserializable and not semantic false. It stores no owned error/model/result cache. Existing first pending failure wins. Actual old later writer/root/final-read errors keep their old priority and dominate this pending observation failure. Ordinary None has no new error path.

After valid completion,validate every selected row range against the actual raw slice and actual completed root. Rebase only its actual checked source offsets into the already successful raw-copy start/end. The actual parent/root range excludes external trivia. Commit those rows only against that exact successful copy,with no output reparse or ownership-by-equality inference. A failed old copy cannot commit. Incomplete/mismatched/untrusted public cache remains literally serialized by the same old branch but gains no table eligibility. Successful public raw replacement with a new genuine typed last winner is qualified by this actual reader and copy,not by cache flags.

#### Actual cost and decisive controls

For each selected preserved-table branch with Some observation and nonempty raw,at most ONE additional existing cached-table reader/model invocation is permitted after successful old copy. Its real existing parser buffer,namespace-context allocations,typed model and nested parsing are new work and memory,not inferred from byte equality or credited as Source. Record the added producer read separately in test observations from the one/two mandatory complete-unit readers. Reader/model/context lifetime ends before the next child. No new product quota,budget counter,TLS,cache,semantic vector or public fault API is added. Ordinary None and changed typed branches perform zero of these reads. No extra writer or canonicalizer is run.

Existing-module controls must cover unchanged cached flat and nested families,Word aliases/default namespace/local shadows,partial/duplicate LAST successful assignments and later no-assignment/foreign peers. Include all twenty-field concrete owners over the full story matrix,actual nested borders/margins/position/shading/look and opaque/revision exclusion. Public cache replacement with equal current/original values must qualify only a genuinely complete matching source,including a new physical winner. Typed mismatch,wrong/foreign root,cleared/empty/None caches,root/trailing ambiguity,unbalanced XML and absent actual parent context must remain unowned with unchanged ordinary serialization/Result. Changed/no-cache typed emission keeps its existing ownership.

Use actual bounded writers to show raw-copy IO occurs before any new producer read and no ownership commit. Later required-writer IO must dominate pending new metadata/ReaderIo failure. Assert exact ordinary bytes separately from record membership,actual root/parent/range and last-group identities,one real added producer read where promised,zero on None/changed/failed-copy paths,and model/context drop before sibling. Preserve all existing main/default/selected/mixed controls with precise source applicability or affected qualification. No B1/full165/Native/final completion is granted by this amendment. Independent contract review must close before any product implementation.

### Q1253 INT approval

Root adopts this bounded amendment after independent contract pass1 ee71457d with zero defects, smells and nitpicks. It authorizes only the concrete selected cached-table implementation described above. The additional actual reader and lifetime costs remain explicit. No Source allowance, B1 enablement or completed runtime gate is inferred. Actual implementation and discriminating local qualification remain required.

### Q1258 and Q1259 implementation findings

Root adopts independent implementation pass1 9533bb18. Native23 compiled only and failed with E0061 at the existing scalar-emission private Style writer call. Q1258 supplies None for its new borrowed publication-header argument, preserving that scalar fixture and predicates. No artifact or test body was produced, and all eight dependent stages remain unvisited.

Q1259 restricts only the two new strict cached-root leading and trailing Text guards to XML S, namely space, tab, carriage return and line feed. The previous ASCII-whitespace predicate included form feed, which the pinned parser can deliver as Text. Add actual leading and trailing form-feed exclusion controls with unchanged ordinary literal copying, plus genuine XML S positive trivia. Old None parsing and global helpers remain unchanged. Prior failed source and runtime evidence stays immutable. The corrected coherent component still requires actual qualification and independent review, with meaningful fault and full feature gates pending.

### Q1253 local cached component qualification

Implementation pass2 89c2ad25 is clean at source level. The separate actual Native24 runtime assessment a606d1d0 qualifies all nine commands and complete six positive, eight untrusted-cache, six read/drop/error-order and fourteen context cases. Q1258 and Q1259 are locally qualified, with before/after form-feed literal preservation and exclusion, all four XML S characters accepted, and exact root ranges. Earlier Native23 compilation failure remains preserved. No bad-ASCII sensitivity has run.

This is the cached-table component only. The whole165-field and23-family/caller census, B1 omission implementation, meaningful final-source mutants, HLD completion, full working microscope, scoped feature gate and all final consumers/oracles remain pending. The next source work is one coherent existing-module field/caller cohort, with a separate independent read-only map audit on an immutable Native24 source snapshot.

### Q1260 full-field color assignment finding

Root adopts independent full-field contract aspect report9794ec5d, one defect and zero smells or nitpicks. Existing tint-only and shade-only color branches mutate current fields but omit the actual assignment notification. The real color producer admits these values. A prior val occurrence followed by a tint-only or shade-only occurrence therefore misses the governing LAST successful physical owner choice. Shared main, default, conditional and nested RPr readers use this path. B1 remains disabled, so this is an ownership-contract defect without an observed output-corruption claim.

Report the actual successful tint and shade assignments through the existing styles_assigned gate, preserving ordinary parsing, clearing, raw retention and emission. Add real isolated-emission and grouped partial-LAST discriminators within the coherent full-field cohort. Preserve an actual unfixed source and obtain qualified cohort evidence before claiming repair success. No new observer framework, Source allowance, quota, public API or helper module is authorized. The whole field/caller matrix and subsequent B1 and feature gates remain pending.

### Q1261 to Q1263 full-field preparation findings

Q1261 corrects only the preparation manifest from a bare list to the existing runner object-members schema. The stopped first launch created no child or runtime result. Its failure and original packet remain preserved. The subsequent actual Native25 reached one LIB compilation and failed with E0599, without an artifact or any of sixteen dependent stages. Q1263 changes only the paragraph-mark test borrow from as_deref to as_ref for the existing Option of a concrete RPr value.

Root adopts independent full-field test review2f2ca0e6 as Q1262. Wrapper-local absence alone does not exclude an incorrectly owned known descendant inside raw or revision source. Derive qualified physical forbidden subtree ranges from actual input and ordinary XML independently of planner records, then reject every ownership root contained inside those regions. Preserve independently eligible enclosing/root and typed attribute-carrier ownership. Apply the same discriminator to opaque shared-caller contexts. This is a test-oracle defect, not an observed product corruption.

Batch these test-only corrections before the next shared full-field compile. Keep the actual165-field and301-context roster, model premises and production hooks unchanged. Q1260 remains deliberately unfixed for the genuine baseline, and B1 remains disabled. No compile failure or authored census supplies semantic RED or full-field qualification.

### Native26 actual baseline and Q1264 to Q1266

All seventeen children actually ran, with no skipped child, transport failure or final guard error. That does not mean every inner case completed. Table40, row17, cell12 and nested23 types with129 typed-member discriminators passed. RPr completed109 field records, then stopped at canonical language-attribute custody, leaving eight later contexts unvisited. PPr completed114 records and exposed two nested-rPr unit failures. Three color callers reproduced Q1260 after valid model, ordinary-byte and unit premises. The fourth stopped at its unit check. Partial groups stopped at the first fonts expectation, leaving seven later contexts unvisited. Source and runtime reports remain separate and immutable.

Root adopts focused diagnostic61a8b41b as Q1264. The actual PPr slot33 constructor and nested RunMAX constructor emit the same physical RPr span. Publication dedup keeps the outer role, while the required reader uses the inner role as the distinct parent. Add only the concrete alias to the existing role-normalization function, preserving all span, parent, generation and complete-unit checks. Qualify real coextensive positives and wrong-role/parent, clear and duplicate controls. This is a product ownership-join defect, not an unsupported fixture or a generic role waiver.

Root adopts full runtime reportaca7e150. Q1265 corrects the canonical-language fixture expectation: old parsing decodes the numeric entity and ordinary attribute writing serializes its decoded value. Preserve exact selected raw custody and assert qualified owner/attribute semantic custody for canonical output, without weakening it to a global character match or changing ordinary behavior. Q1266 corrects the alleged fonts no-assignment recipe, whose unknown attribute really appends a carrier and reports an assignment. Use a genuine source-verified no-assignment partner with complete typed/carrier premises and preserve actual raw-carrier assignment as a positive where applicable. Check all shared group recipes.

Batch these findings with the prepared Q1260 flags in one coherent successor before a fixed-source qualification. No full165-field success, B1 omission, whole feature microscope, scoped or final acceptance has passed.

### Q1267 fixed-cohort test-helper receiver

Independent product repair reporta2f2d7e3 finds zero defects, smells and nitpicks in the two color flags, exact concrete role alias and focused controls. Native27 nevertheless reached only LIB compilation and failed with E0599 at the new canonical-attribute test helper. Its sixteen dependent stages remain unvisited, with no artifact or fixed runtime qualification.

Root adopts fixture report912c183d as Q1267. Call the existing pinned namespace resolver through reader.resolver().resolve_attribute rather than the unavailable direct reader method. This receiver correction changes no namespace policy, fixture data, root model, product code or caller contract. Preserve the failed epoch and obtain actual qualification of the coherent fixed cohort. All B1 and final feature/sprint gates remain pending.

### Native28 initial-field qualification and pre-B1 Q1268/Q1269

Independent Native28 assessment58d94f58 qualifies all seventeen children and complete301 field contexts across165 fields, with267 expected owners and34 nonowners. It also qualifies23 nested types and129 typed-member contrasts, six concrete role/parent controls, four color callers and twelve shared groups. This does not promote typed projection contrasts to every possible nested XML runtime or complete the feature. Q1260, Q1264, Q1265, Q1266 and Q1267 are locally qualified within the recorded scope.

Root adopts alternate-buffer contract reviewec390a9d as Q1268. Unsupported public Some buffers must preserve the supplied Vec and return no omissions, while pending and genuine strict errors retain priority. The direct strict reader and original None path stay strict. Actual Native29 fully reaches56 public/internal schedules and reproduces eight no-pending unsupported-buffer failures. Its eight real writer-I/O schedules pass. Seeded allocation and ReaderIo channels are not real allocator/input-I/O observations.

Root adopts unit-fixture diagnostice14983b3 and runtime019db731 as Q1269. The rank255 bad extra is never emitted, so its presence in a model cannot establish reader refusal. Use an actually emitted lower-rank complete known typed failure, with actual bad bytes, original eligible root and independent real non-IO read-error premises before schedule assertions. Correct direct style/default fixtures with their own source-proven typed decoder under actual wrappers and bindings. The first failed unit schedule and six unvisited later cases remain preserved without qualification.

Q1268 API repair source06c8f928 is clean, but fixed runtime and the missing unit controls remain pending. Complete those controls before B1 omission execution. Earlier read/view, conditional identity and cached-table drop/IO evidence remains separately source-bound and does not require an unchanged full-field replay. All Native omission consumers, meaningful mutants, HLD completion, full microscope, scoped and final gates remain due.

### Q1270 failed captured-parse ownership transport

Root adopts independent diagnosticd5aa6f02 as Q-S961-INT-1270 under F-X357. Actual Native30 qualifies all56 public selection controls, eight real writer schedules and three published-unit refusal/sibling/monotonic schedules. Its first direct Style size case proves both real typed decoder errors, then fails the no-pending premise. Four direct proof/read-count/recovery schedules remain unqualified. Runtime reporta25e9755 preserves this exact frontier without inferring the unprinted pending kind.

The source-supported defect is successful-capture geometry transport running after a failed captured semantic read. A partial Unproved nested root cannot be transported as a complete eligible root. Retire or quarantine only that failed subtree and restore the previous frame without transporting incomplete descendant geometry. Preserve genuine preexisting pending failures, real IO, old parser Results, sticky refusal and all successful complete-capture behavior. Never clear pending or weaken the test to obtain semantic false. Requalify the direct first/late Style/default controls, actual read counts and fresh sibling recovery before B1. No formal status, whole-feature or final acceptance follows.

### Native31 failed-reader controls qualified, B1 implementation resumes

Root adopts independent affected-source4138f966 and actual-runtime942b58cf, both zero defects, smells and nitpicks. All seven Native31 children pass with complete eight-unit,56-public and eight-writer ledgers. The four direct Style/default first/late cases now retain actual typed refusal without manufactured pending state, perform the intended one/two view reads and allow genuine fresh sibling recovery. A separate real checked-add overflow retains its genuine first coordinate failure across cleanup and a later allocation-channel notification. It supplies no allocator or external input-IO observation.

Q1270 is locally qualified. Earlier failed Native30 and its source diagnosis remain unchanged historical evidence. Q1268 and the corrected Q1269 fixture controls retain their bounded local qualification. No unchanged full-field confirmation run is needed for this narrow failure-path repair.

Resume the already approved B1 source work directly: complete selected-root namespace omission planning and existing lower compaction, then qualify actual Native full/append/cache/no-op, four proof-owner, two retry and constructor consumers. Preserve exact conservative classifier and error ordering, selected-buffer refusal, source/fragment isolation and every original reader/owner boundary. No further design or permission cycle is introduced. Nonempty omission output, meaningful15 plus ASCII faults, HLD completion, full working microscope, scoped and final acceptance remain pending.

### Q1271 actual Style unit-header omission coverage

Root adopts independent B1 product aspecta686f0b1, one defect and zero smells or nitpicks. The first B1 candidate processes a qualified unit header only as namespace context and counts only descendant property roots. It therefore misses redundant declarations on the actual CT_Style header, including valid emitted extra_attributes on a style with no property children. This is a current approved-scope gap, without an executed nonempty-output claim.

Include actual qualified unit headers through their existing successful concrete producer and complete-unit proof. No new reader certificate, raw QName inference or property-child prerequisite is permitted. Retain the full styles root as destination context, exact lexical omission, required rebindings, unsupported alternate-buffer decline and all existing error boundaries. Qualify Style-header positives with and without child roots and bounded required/foreign/unqualified controls in the shared old/fixed cohort. Do not invent a current redundant docDefaults declaration where its actual writer emits none. Preserve the original candidate and ended review. Actual runtime, full feature and final gates remain pending.

### Q1272/Q1273 shared omission oracle corrections

Root adopts independent tests-only report6d1f46ed, two test defects and zero smells or nitpicks. Q1272 scopes the expected property declaration to its actual qualified property opening under the actual Style owner. The current global token search can select the destination styles-root declaration for same/default cases. Require checked physical containment and exact token bytes without consulting returned planner ranges. The Style-header aggregate already bounds its own target correctly.

Q1273 preserves the existing provider closure as the conservative comparison baseline. Ingress RPr literals without local Word binding are closed before retained replay. The property fragment premise must assert that actual expected closed output. Both aggregates must independently include every eligible provider-created Word declaration, including the Style-header aggregate with property children and cases whose named q/default declaration remains required. Preserve exact range equality and every other byte, with no ignored extra omission or planner-derived expected target.

Neither shared epoch has run and no RED, fixed output or twenty-case completion is granted. Preserve the sealed original source/prep and the ended review. Correct tests only, keeping the independently clean product prefix and Native snapshot unchanged, then qualify the shared old/fixed cohort. No formal status, product contract or final acceptance changes.

### Q1274 actual lower-compactor cursor type

Fixed Native33 reaches LIB compilation only and fails with E0689 at the new compactor checked_add. Its write cursor initialized as an unconstrained integer needs the concrete usize byte-offset type already required by count and Vec indexing. Annotate only that local initializer. No numeric conversion, public API, namespace policy or test oracle changes. Preserve actual failed compiler diagnostics, absent artifact and fourteen unvisited dependent commands. Actual OLD Native32 remains separately applicable, with its complete shared-test baseline and exact fixed restoration. No fixed semantic qualification is granted.

### Q1275 immutable source handover erratum

Source3 HANDOVER line5 carries a stale statement that OLD and fixed outcomes remain unrun. Preserve that sealed evidence and read it with this correction: actual OLD Native32 completed15 commands, six qualified behavioral RED bodies and public56 GREEN. Fixed Native33 reached only LIB101, with no artifact and fourteen unvisited commands. Native34 remains unrun at its grant. The exact correction is also embedded in the Root grant. This changes no source, test, contract or runtime outcome and requires no replay.

### Actual lower B1 transition qualified, Native consumers remain

Root adopts independent OLD32 runtime02d5f86e and fixed34 runtimeda139d37, both zero new defects, smells and nitpicks. OLD32 actually completes15 commands with six qualified behavioral RED bodies and public56 GREEN. Fixed34 actually completes15 commands with all seven bodies GREEN. All ten unit-header and ten property-scope cases pass exact independent ranges and bytes. Five-layer10, earlier/default2/0/2, nested4 opaque custody, scalar FIRST/group LAST and all56 public controls pass. The same complete test module binds both actual product epochs.

This locally qualifies the bounded lower omission transition and Q1271 through Q1274 within those actual scopes. The actual fixed33 compile failure stays preserved, and Q1275 stays an explicit immutable-packet erratum. Four nested examples are not all possible nested runtime contexts. Source/fragment behavior retains its named premises and separate scope.

Continue actual Native full/append/cache/no-op/reopen and error/proof/retry/constructor qualification before claiming feature readiness. Include the actual retained docDefaults unit header in the remaining default/full publication controls, using its real replay producer. Keep original source prefix/tail, required binding and earlier-child custody. Meaningful15 plus ASCII faults, HLD03/04/10/14, full working microscope, scoped and all final gates remain pending. No formal completion or integration is granted by lower B1 success.

### Q1276 actual Minimal and compatible construction fixtures

Root adopts the source-backed correction to the first Native proof-owner fixture. Minimal construction uses new_word_package and starts without a styles part or parsed cache. Its observed fresh work is0/0 and first publication1/2. WordCompatible creates an actual fresh cache proof1/1 and retains its no-op first-save0/0. The author corrected these distinct existing branches before execution. Preserve the original cc snapshot and ended first aspect, whose clean conclusion missed this contradiction, with the independent affected reassessment. No constructor policy or product change is selected. Current Native tests remain unexecuted.

### Q1277/Q1278 actual Native compile findings

Native35 reaches only LIB101, without an artifact or any of fourteen dependent catalogue/body stages. Root adopts actual E0599 and independent runtimef9dd5e12 as Q1277. The test borrows Option of concrete AppProperties through as_deref, but the actual constructor takes a reference to that value. Use as_ref only. This changes no constructor behavior, fixture data or API. Earlier source assessments do not establish compiled typing.

Q1278 groups thirteen actual dead_code diagnostics for fourteen obsolete lower reader/writer wrappers left by observed-core routing. Audit real production, test, feature and target references before cleanup. Remove truly unused private wrappers or constrain genuine test-only consumers appropriately, preserving any real supported caller. No blanket lint suppression, public API removal, new parser, module or Source policy is authorized. Batch narrow cleanup with the test receiver fix before the next Native qualification. Actual Native outcomes remain pending.

Root adopts Q1278 diagnosticb2d3d6d2. All fourteen cited definitions are private or crate-private forwarders. Thirteen lack a genuine consumer, including one only referenced by another dead wrapper. The numbering wrapper has four actual test callers. Remove only these definitions and retarget those four calls to the existing observation function with identical operands and explicit None, retaining all assertions. Keep public entrypoints, live same-named methods and actual reader/writer cores. No non-test feature or target consumer was found. This carries actual lower behavior within its unchanged active paths and grants no new runtime success.

### Q1279/Q1280 actual append fixture domains

Root adopts independent Native36 diagnostic e0e0709b, two fixture defects and zero smells or nitpicks, alongside actual runtime daa97559. Q1279 moves the intended new suffix redundancy from a local Word declaration on the literal Style header into an actually qualified property root. The existing conservative append scanner excludes that header form before compaction. Its sufficient static conflict is not a printed observation of the exact rejecting return. Preserve the classifier and actual append, fit, work, byte, proof and cache-state assertions. Full-fallback success cannot replace the intended append positive.

Q1280 restores only this literal-append test's conservative reference construction using full_publication_plan conservative bytes and existing root replay. Apply that meaning to its deciding fit/model references, including the later append comparison as applicable. The shared style_append_full_writer helper retains normalized semantics for real full-fallback callers. Keep the strict generated-length bound and all prefix/tail, model, counter, save and reopen assertions. No padding, capacity change, classifier relaxation or public output baseline change is authorized.

Native36 actually compiled without warnings and completed five passing bodies. Full/default, profiles, real retries, checked constructor and existing full/append evidence remains independently applicable. Neither failed append fixture supplies its missing positive or unvisited lifecycle observations. Correct the two test bodies only and qualify them in one fresh Native build, reusing unchanged actual passing consumers rather than repeating them for fixture-only edits. Full feature and final acceptance remain pending.

### Actual Native append closure and remaining local gates

Root adopts independent affected sourcefff3e189 and actual runtime4d7af942, both zero defects, smells and nitpicks. Native37 actually completesfive commands and both affected bodies. Cached and uncached nonempty suffix cases qualify actual append, reference/final reads, work3/3 and4/4, exact old bytes, fit, cache/no-op and save/reopen. The literal body qualifies its strict conservative fit, first append and save/reopen, then a separate later append comparison. No extra reopen after that later append is claimed.

The five Native36 passing bodies remain separately source-applicable through identical functions and unchanged production. This is not a fresh seven-body replay. Q1279/Q1280 are locally qualified, with original failed premises preserved. The selected lower and Native functional cohorts now pass within their stated scopes. Meaningful15 plus ASCII sensitivity, four HLD updates, full independent working microscope, scoped gates and preparation/integration remain. Final union, Word, installed, resource, CI and SemVer gates are unchanged and pending.

### Q1281 full microscope roundtrip oracle

Root adopts independent full working microscope pass1 cbb1c228: one stale test-oracle defect, zero additional production defects, zero smells and nitpicks. The existing round_trip_styles expectation adds three provider closures and then demands them from the current full publisher. Current B1 intentionally removes those selected redundant declarations. Preserve historical935/1148 evidence and every immutable49 baseline. No output re-recording or production change is selected.

Retain the explicitly constructed closed form as an independent conservative-plan/fragment expectation, and independently assert that full publication removes only the permitted closures, preserving every other byte. Keep actual typed values, reparsed model and repeat/reopen stability. Qualify the corrected test in the current pristine lower batch. No source-only review or unperformed body is a new actual pass. After remediation, perform the next full working microscope over the actual final diff with explicit applicability for unchanged scope and the later K10 control. Meaningful faults, scoped and final gates remain pending.


### Q1282 actual pristine fallback oracle context

INT adopts independent pristine Native38 pass1, report41f1cc9f8848f68095f9d805ff7f8e19d2fe469033de2a73e0aae2cb01703a80. All25 children actually waited with exact source and artifact guards. Only BODY7 fails its fallback-output comparison after the actual conservative outside-fit and classifier None premises succeed. The actual and expected buffers differ only by94 bytes comprising two redundant q and mc declarations in selected Heading1. The helper compacts before replaying source root bindings, while Native correctly plans omissions against the actual replayed destination. This is a stale test oracle, not an identified shipping defect.

Authorize only the existing negative fixture to independently locate its unique selected Heading1 opening, prove both exact local prefixes and decoded URIs equal the actual root bindings, and remove exactly those two declaration spans with one separator each from its expected buffer. Preserve every other byte, raw and opaque data, typed model, actual conservative fit and classifier predicates, output and no-copy observations. Do not change production or the shared helper's other callers. Preserve failed38 as immutable evidence. Independently assess the correction, then rerun the affected actual Native body before variants. Corrected Q1281 roundtrip and the other ten passing bodies retain their explicit current source applicability. No mutant, scoped, final or completion credit follows.


### Q1283 unused affected-request coverage metadata

INT records an explicit metadata erratum for Native39 prep1 REQUEST.expected_authored_coverage. Its obsolete suffix_cache_states2 and existing_literal_append_body1 entries are unused copied metadata. The actual selected scope, exact argv and sole body are correctly the Q1282 outside-fit test. The Root execution grant supersedes that unused coverage claim with one affected outside-fit body, preserving immutable prep1 and every actual command and guard. No source repair, repeated qualification or additional coverage is implied.


### Q1282 affected actual qualification

INT adopts independent Native39 pass1, report4efd5f2199200e84f422971257033b989dc72ebd6363f4e45520293e70aa5b01, zero findings. Actual Native LIB, exact catalogue and affected outside-fit body all pass with current233 source/contract/HLD guards and the real freshfalse Cargo artifact. The complete conservative fit, direct classifier None, independently scoped expected omissions, full-output and decline/no-copy assertions finish. Native38's eleven other bodies retain only their exact test-only source applicability, and its failed25 aggregate remains failed. No fault variant has run. The meaningful16 campaign, restored qualification, scoped and final gates remain due.


### Q1284 through Q1288 scoped strict lint remediation

Actual scoped Clippy1 exits101 with137 lower-library diagnostics. Full raw logs remain in worker scratch F-X357-scoped-clippy1-20261128, and canonical scratch F-X357-clippy1-diagnostics-20261128.json inventories every path and line. No Native lint pass is inferred after the lower failure. Root adopts all five diagnostic groups below, covering every occurrence without lint suppression, new helpers, source-policy changes or reduced checks.

- Q-S961-INT-1284: manual_saturating_arithmetic, 87 occurrences. Replace only diagnosed checked_add(1).unwrap_or(usize::MAX) with exactly equivalent usize saturating_add(1). Keep every genuinely fallible geometry operation unchanged.
- Q-S961-INT-1285: needless_option_as_deref, 27 occurrences. Use the existing Option of mutable reference directly only at the diagnosed final use. Preserve callback order and object lifetime.
- Q-S961-INT-1286: collapsible_if, 21 occurrences. Collapse only diagnosed nested conditions into short-circuit let chains with identical operand order and bodies.
- Q-S961-INT-1287: if_same_then_else, 1 occurrences. Unify the identical row-range mapping bodies with the exact boolean union. Its bounded row-field reads and range equality are pure, so skipped redundant reads change no observable work or state.
- Q-S961-INT-1288: unnecessary_lazy_evaluations, 1 occurrences. Replace the diagnosed side-effect-free fallback closure with its identical eager value.

Preserve actual73 campaign and the failed lint attempt. The intended repairs are equivalent expressions and control flow. Independent actual-diff assessment must verify that claim before carrying earlier functional or fault evidence forward. Run strict lint again on corrected source and actual affected functional checks as required by that assessment. No automatic claim that all137 diagnostics are repaired follows from this ruling. No formal feature status or final-gate waiver changes.


### Q1289 through Q1291 additional scoped configurations

Clippy2 actually exits101 with ten diagnostics representing seven unique sites. Three unused-mut sites appear twice across configurations after Q1285's final-use borrow cleanup. Register Q1289 for removing only those three unnecessary binding mutabilities. One newly reached test-only nested condition is another Q1286 occurrence, with the same short-circuit correction. Register Q1290 for two test fixture default-field assignments, using identical concrete struct initializers. Register Q1291 for the partial-property matrix tuple annotation, using one local concrete type alias with no new generic, helper or module. Preserve every test value and assertion.

Root adopts all seven narrow repairs. The initial137 findings and failed Clippy1/JSON/2 epochs remain preserved, with no Native success or functional replay inferred. Independent affected review and actual strict gate must cover the final source. No lint suppression, scope reduction or new behavior is selected.


## Local integration checkpoint, 2026-11-28

F357 is implemented and locally integrated as reviewed at41e66da37bcd799a056e4e167adc047b21598c3f. Source head a18d939b and validated handoff tip ac4e0230 remain on retained branch work/f-x357-codex. All14 integrated source/HLD changes reverse to recover the prior canonical tree byte-exact, preserving neighboring work. The handoff is consumed into permanent custody, not left staged or active.

The post-status pinned policy suite passes256 tests with2 skipped in226.853s. Permanent custody s961-f357-codex-integration-20261128 holds archive e2b9e94ec7ed5a4ab8a11e01ecb2e01be991518d25e1a581fd7a35d27a4ee706,542524751 bytes, with all4685 members reopened and authenticated. The historical worker plan and all failure epochs are retained. Normal clean worktree removal and exclusive tmp target removal complete, accounting for12720435200 du bytes. Physical free space is not measured.

Final gates, exact deterministic hash/render delta inventory, native/installed/schema/resource obligations, controlled CI, SemVer/version/review/close and final ledgers remain pending. The plan remains approved and the feature reviewed, not completed. This checkpoint supplies no implicit formal dependency completion or publication. The overlapping source lease is released for dependency-independent approved work such as F399.


## Approved genuine LOCAL provider implementation checkpoint, 2026-12-01

INT explicitly adopts the corrected direction2 LOCAL contract in .claude/scratch/F-X357-LOCAL-provider-direction2-20261201. Its complete operative conjunctions follow below. Independent conditional contracte5da3908, actual current-prefix applicability4f4968e7 and different affected correction9ca9f90a9afb4fc76a2eebbf83f960015c056990fadad0a447dee0a0f6864acb are consumed together. Q1856 corrects one existing styles test with two logical assertion changes across three hunks. Historical direction1 and ended reports remain immutable, with explicit errata.

Actual source a18d939b, consumed handoff ac4e0230 and integrated41e66da37bcd799a056e4e167adc047b21598c3f are authenticated. Completed F342 integration0b24731d is an actual ancestor of claim Base69c4af79. Current355 source and config30 exactly match the actually qualified canonical F381 integration-v2 prefix. The independent applicability assessment joins unchanged Core/styles algorithms, all bounded F357 functional/fault/scoped evidence and separately qualified later reader/Native changes without reattributing old executions. No missing additional LOCAL functional or fault replay remains for this exact prefix.

Root reauthenticated durable542524751-byte archivee2b9e94ec7ed5a4ab8a11e01ecb2e01be991518d25e1a581fd7a35d27a4ee706 against its original4685-member custody proof, exact consumed handoff and historical worker plan. Root authenticated and read the archived ordinary strict Clippy3 RESULT/stderr against original member pins: actual waited exit0 for Core/lower/Native alltargets/allfeatures/locked/offline/jobs2 and warnings denied. Independent lower13 and Native3 semantic fault/restoration reports and full working microscope3 retain their bounded source applicability. This is actual prior scoped proof with the reviewed bridge, not a fresh current universal lint run.

Under WORKFLOW dependency-prefix rules, F357 implementation is now completed locally in existing run state and done delivery cells, with owner cleared. Plan status remains approved and final ledgers remain pending. Future F355 claim must contain this actual integrated provider ancestor and satisfy all its own whole-design/representative and actual F405 provider obligations. The QName export alone does not qualify F355. Fresh256-policy with2 skipped and affected metadata checks run after this status change.

Final integrated verify full, immutable49 deterministic XML/render and exact reviewed namespace delta, Word/schema, installed/native-oracle/resource, F286 NativeAll/PythonAll/RSS/timing, authorized hosted CI, three-host SemVer/F321, sprint review/close and final delivery ledgers stay pending. No oracle-only item was relabelled LOCAL, no baseline changed and no push/tag/publication occurred.

### Complete adopted corrected LOCAL boundary

# F357 ordinary LOCAL provider checkpoint proposal

NORMAL INT process and contract proposal, not review, source authority or completion. Read this first. F357 is locally integrated and reviewed, with its ordinary local implementation gates and full independent microscope complete. F355 formally consumes the sole Core QName export. Recommend the existing WORKFLOW dependency-prefix route, while retaining all final acceptance debt. No private controller, process snapshot, saved executable or runtime route is selected.

## Proposed genuine LOCAL boundary

Require authentication of actual source a18d939b, handoff ac4e0230, integration41e66da37bcd799a056e4e167adc047b21598c3f, completed F342 provider ancestry and actual current canonical ancestry. Consume actual OLD32/fixed34, field301/165 and nested23/129, complete-unit/error/drop and Native36/37/39 evidence only through their independently assessed source applicability. All16 meaningful Native40 faults and exact restoration, clean full working microscope3, actual final strict Clippy3, fmt/prose/adapters and source/HLD integration correspondence must genuinely qualify. An old draft or prototype result does not qualify.

The declared provider use is existing oxml_core::xml::validate_xml_qname with its exact borrowed-prefix/error signature. Its complete current file remains byte-identical to integrated41e66. Source type and actual public call use must be covered by applicable existing real compilation/consumer evidence, not export-name arithmetic. Do not claim F355 implementation or namespace-chain qualification from that provider.

Four of ten originally affected source files have later integrated changes. Current styles production is exact, with only one strengthened ordinary test containing two logical assertion changes from integrated section-reader work. Lower document, paragraph_properties and Native document have other integrated product changes. Require independent affected applicability assessment of these actual changes before adopting earlier F357 functional/fault evidence for the CURRENT dependency prefix. Preserve genuine completed providers and each later story qualification. Run only missing affected focused reconciliation if needed. No full suite, broad replay or oracle is authorized by this proposal.

After independently clean contract/applicability assessment and actual missing LOCAL checks pass, Root may explicitly adopt this LOCAL boundary into the sole approved F357 plan, record completed implementation in existing run state and done cells, clear owner and run required256-policy suite with2 skips. Keep plan approved, all named final riders pending, no AS_BUILT or SPRINT_TRACKER entry. Preserve exact source/provider lineage and distinguish current prefix from producer executions. Reviewed status alone is never sufficient. No state transition is authorized by this draft packet itself.

## Retained final acceptance

Final integrated verify full, immutable49 deterministic XML/render and exact reviewed namespace-deletion delta inventory, Word16.115/schema, installed bindings/resource and native-oracle obligations, F286 NativeAll/PythonAll/RSS/timing, authorized hosted CI, three-host SemVer/F321, sprint review/close and final ledgers remain pending. This proposal changes no product, expected output, baseline, source ownership, public API, allowance or final oracle. No requirement is waived or called LOCAL if it is actually oracle-only. If any selected LOCAL item needs an unavailable oracle, leave the formal dependency uncompleted and identify that exact item.

## Requested independent assessment

Assess whether the proposed boundary is a genuine allowed LOCAL provider checkpoint under WORKFLOW. Verify actual qualification correspondence and identify concrete remaining evidence by path and line. Do not manufacture findings from deliberately retained final debt. The current sole plan still records reviewed rather than completed. A separate source-applicability assessment can follow if this contract is closed. No formal transition, compiler or execution follows from authoring this packet.


## Q1856 documentary correction and actual applicability

This distinct successor corrects only the count above. All three styles diff hunks are within generated_style_properties_and_section_children_keep_real_geometry, one test with two logical changes. Original direction1 e561510b and ended LOCAL contract e5da3908 stay immutable. ERRATA.md explicitly corrects the earlier report count. No source, gate, expected output or applicability policy changes. Independent current-prefix applicability report4f4968e7 establishes the substantive bounded correspondence, with only this documentary N1 still pending. Different affected review must close that correction before Root sole-plan LOCAL adoption and any status change.


### Actual post-status checkpoint result

The LOCAL implementation transition above is now recorded through the workflow helper as completed, with done delivery cells and no owner. Plan remains approved and every named final rider remains pending. Author-time reviewed/pending labels inside the copied supporting proposal describe its earlier capture and do not supersede this actual checkpoint.

Required pinned policy suite actually passes256 tests with2 skipped in120.576s after the status change. Root owned46107 actually waited exit0, child49167 waited0, exact logs and result are sealed in .claude/scratch/F-X357-LOCAL-policy-20261201. AUTOGEN backlog summary was mechanically regenerated from real status rows. No final AS_BUILT or SPRINT_TRACKER entry is written. Actual F357 source integration41e66 remains the required completed provider ancestor, and F355 still has independent draft/representative/actualF405 readiness barriers.
