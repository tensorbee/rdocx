# F-X357, full styles publication in its actual destination namespace scope

**Status**: draft
**Sprint**: S96.1
**Size**: M
**Depends on**: F-X342
**Test gate**: regression

Draft refinement6 follows the current-consumer correction and representative prototypes. The plan remains draft.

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
