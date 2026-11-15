# F-X357, full styles publication in its actual destination namespace scope

**Status**: draft
**Sprint**: S96.1
**Size**: M
**Depends on**: F-X342
**Test gate**: regression

Private revision3 normal design candidate. No source/prototype/build/test execution or independent approval is supplied. R1 and partial R2 remain immutable. This revision recommends an explicit preservation exception and an additive concrete public seam for INT consideration. Neither is approved by writing this candidate. B1-B4 below distinguish a proposed mechanism from the actual evidence still required before approval.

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

## INT revision3 draft disposition

The INT fully read revision3 and HANDOVERd24a377a. Adopt B1 as the recommended exact selected-root namespace-attribute exception and B3 as the proposed conservative-first, suffix-only append mechanism. This replaces generated-origin inference as the draft direction. The proposed opaque public plan API remains a proposal until its two actual consumers, shared selectors and real operation/backend admission are proven. No Source phase or implementation approval is granted here. B2 actual selector/backend accounting and B4 exact samples remain HARD blockers. A separate read-only continuation investigates them before any prototype authorization. All proposed execution and API/output obligations stay pending.
