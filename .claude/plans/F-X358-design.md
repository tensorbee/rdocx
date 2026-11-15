# F-X358, Place ruby under its actual run owner and retain its imported base text

**Status**: draft
**Sprint**: S96.1
**Size**: L
**Depends on**: none
**Test gate**: regression

Canonical coherent revision6 draft adopted by the INT after full623line candidate/HANDOVER read. Normal designer `/root/contract_337` synthesized the immutable private candidate. INT has adopted the described COW/comparator/structural-text and concrete Field lifecycle directions for draft/prototype consideration only. No model/API/default/geometry/Source change is approved. No Source lease, product/test/probe/Cargo/target/canonical/review/status/commit write or new semantic execution occurs here. A different actual author must independently review this design. B1-B4 below remain hard before approval. This is one complete candidate, not an append-only amendment or second canonical delivery record.

## Problem

Current CT_P/ruby.rs incorrectly stores ruby as a paragraph sibling with flattened base runs and base_start/base_end. Fresh public authoring publishes ruby under p and omits required rubyPr. Valid imported run-owned ruby survives raw save but loses its base from current text. A parent wrapper patch alone neither fixes mixed physical ownership nor supplies required properties. F358 owns the core model, publication, base text/editing and layout. F345 separately consumes its actual completed provider for Markdown's BASE (ANNOTATION) reading form.

Preserve the physical outer run, outer properties/attributes, mixed neighboring items, each annotation's own base/rt runs and all unmodeled bytes. Do not store duplicate physical owners or retain lying flat ranges to preserve a signature. Breaking lower Rust structure/index contracts are explicit. Existing Native paragraph ruby method signatures remain available, with the precise indexing and migration below.

## Spec reference

- docs/hld/14-development-backlog.md:9865-9879, F358 L/no dependencies/regression and Q-S961-INT-78/80, plus the F345 provider clause at its named heading.
- docs/hld/04-opc-and-packaging.md:1808-1826 currently states the incorrect paragraph ownership and typed/raw boundary. Lines2652-2665 and2886-2901 describe nested owner/resource/capture rules that must compose with actual Ruby constructors.
- docs/hld/08-rendering-spec.md:3162-3181 describes annotation/base measurement, baseline, distribution, base-only extraction and explicit geometry. Its flat span description must change with ownership.
- docs/hld/10-bindings-spec.md:101-178, total current paragraph/run access, actual owner/handle invalidation and staged publication, plus the named Word HTML/Markdown conversion sections and their exact existing consumer routes. F345's canonical draft explicitly depends on actual F337/F358 and chooses BASE followed by ASCII space and parenthesized annotation, with empty cases separately defined.
- [SDK Ruby remarks, view3.0.1](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.ruby?view=openxml-3.0.1) identify run parents, not p. WordprocessingML r is the implemented route. Math r is a separate grammar and remains explicitly unsupported/preserved here.
- SDK release v3.0.1 commit77bd9e991740fe4f2efb4fc1c8f85c91de3cf2ac, immutable [WordprocessingML schema JSON](https://raw.githubusercontent.com/dotnet/Open-XML-SDK/77bd9e991740fe4f2efb4fc1c8f85c91de3cf2ac/data/schemas/schemas_openxmlformats_org_wordprocessingml_2006_main.json), SHA-256b29e60a07afc3e0a4695eecca6c2a7a35070eb81f53a2f11033c6df6f946212b,1852316bytes.
- Same commit's immutable [generated particle source](https://raw.githubusercontent.com/dotnet/Open-XML-SDK/77bd9e991740fe4f2efb4fc1c8f85c91de3cf2ac/generated/DocumentFormat.OpenXml/DocumentFormat.OpenXml.Generator/DocumentFormat.OpenXml.Generator.OpenXmlGenerator/schemas_openxmlformats_org_wordprocessingml_2006_main.g.cs), SHA-256145e7fb557b25e3b4a7924f9867ee5fbf7c58a4b34aed43b4759360d5dc99971.

The exact generated Ruby particle requires rubyPr, rt and rubyBase once each, in that order. RubyProperties requires rubyAlign/hps/hpsRaise/hpsBaseText/lid once each in sequence, with optional dirty last. Their val attributes have their own required validators. PhoneticGuideRaise at generated lines32699-32731 uses Int16Value. HpsMeasureType at10892-10929 has Office2007 numeric2..3277 and a later UInt32/unit-string union. Do not invent3277 as a universal font-size maximum or call legal unit strings off-schema. LanguageId at32741-32775 requires val with maximum84characters. SDK-PIN.json and SDK-GENERATED-PARTICLES.json retain the exact identities/cardinalities, not guessed absent Occurs defaults.

This pins structural/numeric rules, not Word behavior or full schema validation of a saved package. Additional legal RubyContent payloads include wrappers/fields/control/custom XML. The proposed typed only-runs child boundary is a model limit, not a statement that other legal payloads are invalid.

## Current source and actual evidence

The immutable custody HANDOVER was read first at s961-f358-feasibility-codex-1/HANDOVER.md. Existing FEASIBILITY/CANDIDATE-CHECKPOINT, raw sources, outputs, SDK files and SHA256.json remain unchanged.

SOURCE-PINS.json records the actual R6 canonical files, including current F342 namespace and F360 Field integration bytes. The canonical source was initially staged by INT for F360, and was not clean. That state is recorded without being changed by this designer. Earlier source hashes in R2 remain historical at their own snapshot, never promoted to current full-file identity. Re-pin complete actual sources/configuration before any authorized prototype or claim.


The parent public probe and this agent's11import shapes/authoring/split campaign use authenticated initial F343 prototype libraries, not final current Native. Relevant Ruby/text/paragraph sources match the canonical source boundary. Valid run, alias, hyperlink, accepted insertion, inline control and simple/complex field-result imports retain XML but omit BASE from current text. Mixed L/R/two-Ruby source omits both bases while retaining other text. Deleted content stays excluded. Legacy paragraph-sibling input produces BASE and one typed annotation. An attribute-bearing Ruby remains opaque. Outer properties/producer attributes/order retain expanded identities, not a claimed byte-verbatim/schema/native result.

Actual authoring outputs LBASER and old range1..2. Base split offset2 produces old range1..3 without text change. Saved source remains p-owned and lacks rubyPr. Executable6b36078c and loga2657183, full hashes in RESULT.json, have actual compile/child0 with source guards. One earlier scratch compile failure is retained without semantic credit.

The separate deterministic layout campaign has three nominal default cases11/13.5/24pt. It observes base/annotation/raise11/5.5/9.625,13.5/6.75/11.8125 and24/12/21pt. Actual executablea756c326/logd7d5ea0e and compiler/child0 are in GEOMETRY-RESULT.json, with a separate initial field-name compile error retained. These are existing qualified observations, not new runs, timings or an actual fixed geometry result. All dependencies from those campaigns were released and no current target availability is assumed.


Historical evidence lives in /private/tmp/s961-f358-feasibility-codex and durable custody s961-f358-feasibility-codex-1. R2 source/consumer inventory and HANDOVER are in /private/tmp/s961-f358-design-2. R3 exact comparator/text proposal, R4 COW feasibility and R5 Field reachability/API proposals remain immutable in /private/tmp/s961-f358-design-3, -4 and -5, each with its HANDOVER and hashes. INT adopted their stated draft directions only. SOURCE-PINS.json authenticates these exact inputs. R6 replaces obsolete active preferences with one coherent contract: no eager deep snapshot, universal generic Field completer, unearned layout Field mutator or universal ordinary-mutation Source precharge. None is retained as a preferred mechanism below.

## Dependency readiness

No formal dependencies, as registered. F345 cannot approve/claim until the actual F358 contract/provider closes and later completes with its required integrated LOCAL evidence. Actual F337 is the other F345 provider. F349's field-display work, F353/F362 Source work and F334 namespace work are neighboring source, not implicit formal prerequisites. Before editing any shared projection, acknowledge current approved contracts and affected workers through INT and re-pin sources. Add a demonstrated dependency only through normal central reconciliation, never a private bypass or an invented completed provider.

F286 Source/resource overlay must compose with the resulting actual source. Its final NativeAll/PythonAll/RSS/timing are not prerequisites for F358 design/local implementation, preventing a measurement cycle. No held F286 worktree is read. Historical worker56a40621/m21ab1c4906/m22focused evidence and all13owner identities keep their original boundaries, never new-source credit.

## Approach

Use existing lower ruby.rs/text.rs/document.rs and actual Native/layout/export files only. Add exhaustive RunContent::Ruby(CT_Ruby) at the qualified Word run owner. Its current owned base/rt/properties/raw values live in the substantive private COW state below. CT_R keeps outer rPr, root attributes, mixed content and positioned unknown children. Remove CT_P.rubies, CT_Ruby.base_start/base_end/base_range and only their flat-span remappers. Preserve all independent hyperlink/control/revision/marker/raw/equation remapping. No second physical owner, paragraph sidevector, public Source API, new crate/module/file or trait/generic framework.

The implementation must change actual RunChildAction/parser/writer, Ruby child actions, paragraph legacy handling, admitted_word_child, WordOwner/resource/source constructors and clone correspondence together. RunContent has no Ruby today, and the old grammar allows the wrong paragraph/fldSimple placement. Correcting that predicate alone does not prove raw legacy no-op capture still works. Qualified owner identity, actual physical ranges and the existing typed/raw constructor policy remain separate proofs.

Native Paragraph.add_ruby remains `(&mut self, base:&str, phonetic:&str)->usize`, creates one actual outer run with one Ruby, one base run and one annotation run and returns a direct-Ruby ordinal. Empty strings remain admitted, with existing actual nonpaint behavior when no visible base. Paragraph.rubies/ruby/ruby_mut keep their exact iterator/reference signatures. ParagraphRef.rubies/ruby keep immutable signatures. They enumerate direct annotations in their actual paragraph's physical runs, in run/content order. Ruby in a distinct revision/control/Field paragraph belongs to that actual owner, not a cloned global side vector. Accepted nested runs remain accessible through existing accepted run paths and item accessors.

Proposed concrete Native additions, unapproved until prototype:

```rust
pub struct RubyPosition {
    pub run_path: AcceptedRunPath,
    pub content_index: usize,
}
Paragraph::ruby_position(&self, ruby_index: usize) -> Option<RubyPosition>
ParagraphRef::ruby_position(&self, ruby_index: usize) -> Option<RubyPosition>
RunRef::ruby_base_run(&self, content_index: usize, base_index: usize) -> Option<RunRef<'_>>
Run::ruby_base_run_mut(&mut self, content_index: usize, base_index: usize) -> Option<Run<'_>>
Paragraph::split_ruby_base_run(
    &mut self, position: &RubyPosition, base_index: usize, literal_offset: usize,
) -> Result<usize>
RunItemRef::Ruby { content_index: usize, ruby: &'a CT_Ruby }
```

Export RubyPosition from existing Native lib.rs. content_index is the CT_R.content slot, never the enumeration index of Run.items, which interleaves retained raw items. The Ruby item carries its true content_index to prevent that false index assumption. Factories require a current actual Ruby slot and valid base index. Wrong kind/out-of-range returns None. Checked paragraph split validates path/slot/base/Unicode-scalar offset, clones the actual owner candidate, reuses existing literal run splitting and commits once on success. Zero/end returns a base-run boundary without a split, an interior offset inserts one base run and preserves annotation/neighboring items. No new public lower split API or forwarding RubyRef wrapper is selected.

This reduces the earlier checkpoint's Run.split_ruby_base_run proposal to a single paragraph checked split: existing Paragraph.edit_run's callback returns unit and cannot propagate an inner fallible edit transaction. The paragraph operation performs actual selection, fallible split and commit, rather than forwarding only. A transient private base-run container may reuse current CT_P.split_run, its exact implementation/resource behavior must be proved. Never fake a paragraph physical base range to do this.

RubyPosition is descriptive current coordinates, not a stable handle, version token or cross-paragraph authority. Structural edits invalidate the caller's saved coordinates, which must be reacquired. A stale coordinate that still names a valid current slot is not guaranteed detectable as stale by this data type. Invalid kind/index must refuse without mutation. Do not promise false identity protection that AcceptedRunPath does not supply.

Migration is exact: old base_range consumers obtain RubyPosition and base_runs indices. Old paragraph.run(base_start) edits select the actual outer owner then ruby_base_run_mut in the existing checked edit_run transaction. Old paragraph.split_run(base_start,offset) uses the new checked base split. Ordinary paragraph run indices remain physical outer runs. Outer split counts only ordinary literal text, with Ruby a zero-width nonliteral item under existing split rules, never text inside the base. Run.set_text replaces all actual outer content, including its Ruby, exactly as its existing replace-content contract. Remove/clone/move of an outer run moves/removes its complete Ruby owner. No old flat-index alias may overwrite L/M/R or another annotation.


The eight COW state accessors below replace direct lower field access in these operations. Native mutable base factories keep Option returns under the existing ordinary mutation contract. Existing direct Ruby reference lifetimes remain tied to the actual paragraph/run owner. They never point into an owned Field projection temporary. Field default/clear operations have their own concrete contract below. Every proposed signature remains UNAPPROVED.

## Parse, source and preservation contract

Move typed recognition/publication to qualified Word run content. Keep rPr before run content and exact mixed Ruby/text/raw order. A typed Ruby writes exactly rubyPr,rt,rubyBase in schema sequence. No paragraph-owned wrapper, duplicate base output or reordering of neighboring raw content. Update lower admitted_word_child, source constructors, WordOwner resource/copy walks, namespace frames, source predicates and Field result paths at the same physical parent. Equal local names in foreign or math namespaces do not authorize Word typing.

Existing only-runs supported RubyContent remains the typed boundary until independently proved expansion. Legal wrappers/content and attribute-bearing Ruby that the CURRENT reader already leaves opaque remain one whole raw owner. A required-name unit/duplicate/missing property form that the old reader instead retains INSIDE a typed Ruby must not silently become wholly raw or lose its existing typed base visibility/qualified geometry merely to simplify default completion. Do not parse opaque bytes again through an exporter or layout shortcut. Preserve unknown/unsupported producer source bytes and their original scopes, with only existing necessary capture namespace completion permitted. No claim that preserving a raw owner makes its unsupported base/annotation visible.

Legacy p-owned Ruby remains whole raw at its existing physical location on no-op save, without silent migration into an r. It is not admitted as a new correctly typed owner merely to retain a false span. Its changed former typed projection/index behavior is an explicit compatibility consequence requiring reviewed tests, not a schema-valid fixture. Existing qualified complete-property geometry controls are recreated through correct new Native authoring/imported run owners and must retain geometry. Any former legacy-input visibility/geometry expectation in actual tests requires explicit classification before approval, never deletion or a hidden baseline update.

Preserve every currently parsed explicit property and old-domain source/geometry case. Read/no-op preservation, a meaningful edit, explicit reset intent and checked refusal are distinct. The COW fact and exact comparison below select only a retained lexical candidate under the actual writer's existing authority. They do not grant Source identity or transform unsupported raw input into a typed owner. Existing CT_RubyPr::read_child assigns known parsed values and keeps unknown/missing/unit children in raw_xml. For such already-typed legacy owners, preserve the current typed state/base projection together with the complete captured owner on qualified no-op, without generating duplicate required slots. A meaningful edit or explicit reset that cannot faithfully represent the retained required-slot grammar needs its exact reviewed disposition. That full-domain preservation/typing/geometry/edit proof remains B3 hard, rather than a newly selected broad whole-raw fallback.

Legal RubyContent is wider than only runs, and a run inside base/rt can itself contain Ruby. The existing supported only-runs boundary is not a statement that other legal wrappers/controls/fields/custom XML are off-schema. Preserve unsupported whole owners without raw layout/export parsing. Within the proposed recursive typed run model, flattening nested Ruby to GlyphRun is not an implementation of nested annotation geometry. No new raw fallback or admission reduction for nested cases is approved. Actual nested parser/geometry/source closure remains B1/B2 before approval.

## Required properties and numeric/default policy

Fresh Native publication and explicit reset operations complete missing required properties only on their private staged current candidate. Fact-qualified unchanged imported legacy/incomplete owners retain their B3 source no-op policy and are not automatically recompleted merely because a field is None. Partial Some properties retain every explicit field and fill missing fields. properties=None resets all missing values from current publication context. Clearing one optional property means reset that missing component, not omit a required XML child. Successfully published/reopened materialized values are explicit stored values. Later style changes do not silently reset them. Callers request contextual recompletion by clearing the desired field/whole properties again.

The complete explicit supported geometry path does not load fonts merely to rewrite values or recalculate defaults. New/materially edited typed low-level owners without required data have no document context and must refuse checked serialization/attachment, not emit invalid defaults. Imported incomplete/unmodeled owners retain qualified raw no-op preservation. There is no ambient language, system-font or arbitrary fixed raise shortcut.

Proposed reduced public coordination helper in existing rdocx-layout engine.rs, unapproved:

```rust
#[doc(hidden)]
pub fn complete_ruby_properties(
    ruby: &CT_Ruby,
    styles: &CT_Styles,
    theme: Option<&Theme>,
    paragraph_style_id: Option<&str>,
    table_run_properties: Option<&CT_RPr>,
    outer_run_properties: Option<&CT_RPr>,
    fonts: &mut FontManager,
) -> oxml_layout::Result<CT_RubyPr>;
```

Its two actual consumers are ruby_inline_item and Native staged publication. This replaces the earlier speculative LayoutInput argument, which would encourage whole story/media assembly merely to save. Refactor the substantive existing narrow annotation measurement to use concrete theme/style/outer context, not another measurement implementation. Native supplies current styles/theme/paragraph/table/outer facts and a deterministic FontManager only when missing properties require completion. Use existing new_deterministic, extract_embedded_fonts/load_embedded_fonts once per completion pass, not once per Ruby. Those functions already bound font-table/payload work. No full pagination, global ambient font discovery or unrelated image/header inventory is permitted for property completion.

Both publication and fresh layout compute missing geometry under the same embedded-plus-bundled tier, current declared style/font context and quantization. Normal/caller-font painting may use its requested tier afterward, but cannot silently change persisted automatic properties. Fresh/saved/reopened exact geometry agreement is qualified to the same deterministic font tier. Caller/system-font widths are not promised identical. Measure actual visible base/annotation sequences with existing narrow shaping/metrics and current resource limits.

Effective base context is docDefaults, table, paragraph style, outer character style/direct rPr, then actual base character style/direct rPr. Inner explicit properties win, outer properties are inheritance, not copied XML. Resolve the first visible nonempty base run's size, with current11pt style fallback only when no effective size exists. Empty/hidden bases use their actual resolved context and metrics-only font resolution, not fabricated visible text. They remain unpainted when there is no visible base. Annotation effective properties follow the same outer context but remain their own source owners.

Missing base size is quantized first, missing annotation size is half that completed base size and quantized next. Measure the completed size values for missing raise, then quantize raise. This deliberately freezes a heterogeneous base to hpsBaseText's one size, unlike the old implicit heterogeneous layout, and requires reviewed expected geometry deltas. Preserve explicit hps/hpsBaseText rather than choosing a new size because a child differs.

HalfPoint::from_pt currently truncates pt*2 to u32. For generated sizes, explicitly reject NaN/infinity/negative/zero and a truncated count outside1..u32MAX before calling it. A size below0.5pt truncates to0 and refuses automatic completion, not saturates. Examples:13.5pt becomes27half-points, half that base is6.75pt, truncated to13half-points=6.5pt, not7pt. No universal3277cap is imposed. Later-unit-string payloads outside the typed numeric model stay preserved raw, not off-schema.

For generated missing raise, use max visible base ascent plus phonetic descent under completed sizes, finite and nonnegative, truncate twice-point value and require0..32767. A generated value9.625pt becomes19half-points=9.5pt. An unrepresentable generated raise refuses atomic checked publication. This is distinct from imported explicit signed values.

Preferred explicit raise storage is `CT_RubyPr.hps_raise: Option<i64>`, measured in signed half-points, replacing Option<HalfPoint>. It retains every currently parsed0..u32MAX value and represents legal signed i16 imports without a cast/clamp. New/edited schema-checked raises must fit-32768..32767, meaning-16384..16383.5pt. Existing imported legacy unsigned values32768..u32MAX remain readable, retain their existing positive geometry and require exact source-backed no-op preservation. They are not silently declared valid Int16. A material change with such an out-of-domain value must refuse before publication until the caller assigns a valid raise. That intentional edit/refusal and struct-field migration must be reviewed, not hidden as all supported values unchanged. Source-backed low-level no-op proof is B3, not an implemented cache here. Reject Option<i16> plus opaque fallback as a solution that would erase previously typed explicit geometry.

Signed layout uses true signed offset r=halfpoints/2. With base ascent/descent Ab/Db and annotation At/Dt, top=max(Ab,r+At,0), bottom=max(Db,Dt-r,0), height=top+bottom, base baseline=top and annotation baseline=top-r. A negative raise places annotation below the base and grows lower extent as needed. Do not convert back to unsigned or clamp it to0. For existing nonnegative explicit r, the old bottom=Db equals this formula only when Dt-r<=Db. Zero/small raise with large phonetic descent must be tested. Existing qualified positive geometry remains a hard preservation obligation: if the formula changes any accepted explicit vector, INT and independent review must resolve the exact preservation or intentional-delta contract before approval. Algebra and the three historical nominal cases do not prove all positive geometry unchanged. No current negative Native/Word failure or successful new signed rendering has been executed.

Missing language uses actual CT_RPr.language/language_east_asia/language_bidi resolved from current styles/outer/base. Select the existing actual font/script slot: East Asian prefers east_asia then language, complex script bidi then language, Latin/high-ANSI language. No selected nonempty value yields explicit neutral und. An explicitly empty inherited selection also yields und rather than reviving a shadowed default. Generated values must be XML-safe and at most84characters. No cultural guess or claim of full BCP47 validation. Preserve explicit Ruby language values with their current spelling, including existing empty/legacy states on no-op, and classify out-of-domain meaningful edits under B3.

| State | Read/no-op | Assignment/clear/publication | Geometry/compatibility obligation |
|---|---|---|---|
| Complete supported explicit properties | Preserve every field and retained source | Explicit edits stay explicit, None component resets only missing data | Existing qualified geometry unchanged |
| Fresh properties=None or partial | Not a missing-data validity certificate | Native fills actual missing required fields, low-level context-free publication refuses incomplete | Declared quantized/default geometry change |
| Legal negative signed raise | Typed signed value under proposed new type | Preserve valid signed value, no unsigned conversion | Actual negative baseline/lower extent prototype due |
| Parsed legacy raise above32767, zero/large numeric sizes, Other align or legacy language/property spellings | Preserve all current explicit states/source and prior geometry, not silently drop | New/edited unsupported state needs exact checked refusal or existing preserved-source disposition, never invented normalization | B3 exact full-domain source/read/edit proof blocks approval |
| Legal unsupported unit strings/children/attributes | Preserve actual existing typed-with-raw-property versus whole-opaque classification, with source fact and old projection/geometry domain | No extra generated required child beside a retained required-name raw slot. Unchanged source retained, unsupported edit has an explicit reviewed refusal/preservation boundary | Already opaque owner has no new extraction promise. Previously typed base/geometry must not be silently lost |
| Legacy p-owned Ruby | Whole raw at original location | No automatic move or typed flat-range compatibility | Explicit old projection/index compatibility delta must be reviewed |

B3 includes current zero/u32MAX HalfPoint states, align Other, missing/duplicate properties and source variants, not merely the easy positive i16 subset. Retaining a full numeric value in i64 is necessary but insufficient source preservation proof. No waiver of existing qualified explicit geometry is granted by this table.


Missing align becomes Center, matching current distribute_ruby_line's default at engine.rs:18171. Preserve explicit align, including Other on qualified old no-op source. dirty remains optional: preserve explicit Some(false)/Some(true) and leave absent dirty absent rather than invent a required sixth property.

The actual current AnnotationContext at engine.rs:18060 lacks outer-run rPr. measure_annotation_line:18073 skips empty/hidden text and builds GlyphRun vectors. Refactor the real style chain assembly, not a duplicated resolver: current style_resolver::resolve_run_properties merges defaults/table/paragraph then character style. The new outer character/direct context must precede actual base character/direct context, not be merged after a fully resolved base. Annotation owns its own properties. Metrics-only empty/hidden completion and recursive inline Ruby groups are not already implemented.

Native build_layout_input is a full layout assembly and not the save completion seam. Reuse actual narrow extract_embedded_fonts/load_embedded_fonts with existing per-font/aggregate checks only when actual selected missing properties require it. One deterministic completion manager per pass can coexist with caller-font painting. Never one manager per Ruby, a full pagination pass, unrelated story/media traversal or an ambient system scan merely to save. New geometry/default/error and measurement behavior remain unexecuted.

Explicit reset intent is carried by the proposed contextual Document::set_ruby_properties transaction below. Its None properties argument requests recompletion even when imported baseline properties are already None, with field_index=None for the paragraph view or Some(index) for a selected current Field. This REPLACES the earlier Field-only Native setter, keeping three proposed lifecycle methods, not adding a ninth COW accessor. No persistent intent flag is needed: compute detached reset values and install only complete Some properties on success.

Ordinary equal-value assignment or a no-op mutable borrow remains a semantic no-op and must retain fact-qualified source. Do not infer reset intent from Arc detachment, mutable history or an equal None value. A materialized Some changed to None is an actual changed current state and remains eligible for Native completion. Earlier A9/A12 wording that callers can request defaults by clearing must be read as this explicit contextual reset operation for the indistinguishable baseline-None case, not an impossible promise to detect the assignment itself. All positive clear/reset cases remain, with separate assertions for None paragraph/Some Field selection. Q-F358-8b exposes this candidate contract decision for independent review, no current API or behavior approval.

## COW current state and retained source fact

A natural Ruby can use one substantive private COW state with these exact proposed internal fields in existing ruby.rs:

```rust
struct RubyState {
    properties: Option<CT_RubyPr>,
    ruby_text: Vec<CT_R>,
    base_runs: Vec<CT_R>,
    raw_xml: Vec<Vec<u8>>,
}
struct RubySourceFact {
    raw: std::sync::Arc<Vec<u8>>,
    word_prefixes: Vec<String>,
    baseline: std::sync::Arc<RubyState>,
}
pub struct CT_Ruby {
    state: std::sync::Arc<RubyState>,
    source_fact: Option<std::sync::Arc<RubySourceFact>>,
}
```

The qualified reader constructs the single actual current state from its existing owned values, creates its Arc once, and shares THAT SAME Arc as fact.baseline. It does not clone the runs/properties for the baseline. A new authored Ruby has state and no source_fact. Clone copies the two Arc handles only. An immutable getter borrows the actual current state. The baseline is private comparison data, never another physical Ruby/base owner or input inventory. There is no CT_P sidevector, separate emitted base, public source accessor, generic wrapper, trait or flag.

This is not a forwarding-only shell: CT_Ruby owns current versus captured state, enforces detachment before mutation, decides exact retained-source versus current writing under real admission and owns Ruby parsing/serialization/base semantics. The private RubyState merely groups the four values that must detach together so no mutable subreference can alias a frozen baseline. It is not a new framework or a general model container.

As long as current and baseline share one immutable allocation, pointer equality proves those particular immutable values are identical. It proves neither Original source identity nor publication permission. After detachment, use the separate exact comparator below to compare current state with baseline. Away/back assignment may match again. Do not replace it with a dirty flag, content hash, source byte equality, public PartialEq or baseline pointer as authority. Source/Field replay admission remains separately mandatory.

Semantic CT_Ruby equality and layout fingerprints read only current state, ignoring fact history and allocation identity. They may compare immutable payload values, with a pointer fast path valid solely for payload equality, as actual DocumentModel does at Native document.rs:8384. They do not grant writer/cache authority. The exact nested Field comparison requirements below remain unchanged. A source fact must not enter model equality or fingerprints indirectly through a derived equality on RubyState.

## Exact public shape consequence, not selected

Current ruby.rs:390 exposes mutable fields. That exposure is incompatible with enforcing private COW detachment: preserving those same public Vec/Option fields would either duplicate mutable state or let assignments bypass the COW owner. An immutable source fact alone cannot intercept them. Do not claim field or struct-literal compatibility.

The smallest explicit shape recommendation is to make these four state fields private and expose concrete borrowed read/mutation accessors. Proposed signatures, all additions/breaks subject to review:

```rust
impl CT_Ruby {
    pub fn properties(&self) -> Option<&CT_RubyPr>;
    pub fn ruby_text(&self) -> &[CT_R];
    pub fn base_runs(&self) -> &[CT_R];
    #[doc(hidden)]
    pub fn raw_xml(&self) -> &[Vec<u8>];
    pub fn properties_mut(&mut self) -> &mut Option<CT_RubyPr>;
    pub fn ruby_text_mut(&mut self) -> &mut Vec<CT_R>;
    pub fn base_runs_mut(&mut self) -> &mut Vec<CT_R>;
    #[doc(hidden)]
    pub fn raw_xml_mut(&mut self) -> &mut Vec<Vec<u8>>;
}
```

These accessors preserve the present ordinary model-mutation allocation/error domain. Existing public vectors/properties and ordinary Native COW may allocate without a live Source operation. No approved rule was found requiring precharged Source work for every ordinary mutable borrow. The accessors therefore need not acquire a fabricated ledger or gain a new Result return solely for COW. Allocation failure retains Rust's current ordinary allocation behavior, with actual finite copy work measured. No public RubyState, DerefMut, builder, generalized callback or Arc handle escapes. Default creates one fresh empty state.

Native Paragraph.ruby_mut keeps `(&mut self, index: usize) -> Option<&mut CT_Ruby>` as proposed in the full draft. Returning the outer owner alone does not detach state. A caller changes geometry with `ruby.properties_mut().get_or_insert_with(Default::default)` and then assigns a property. Clearing uses `*ruby.properties_mut() = None`. Reading `.ruby_text` becomes `.ruby_text()`, and base/annotation/raw vector edits use their concrete mutable accessor. The proposed Native base factories may keep their Option return under that ordinary model-edit contract. A checked Source-internal materialization cannot silently use this ordinary route to escape its actual operation's reservations, identity or sticky failure policy. The concrete B4 methods remain separately unapproved.

The existing range fields/method and CT_P.rubies were already proposed removals. Privatizing properties/ruby_text/raw_xml and using accessors is an ADDITIONAL Rust source break. Existing clients using struct literals or direct fields must migrate to Default and accessors. Native add_ruby/rubies/ruby/ruby_mut signatures can remain, but the concrete authoring implementation must initialize a fresh private state without unnecessary detach. No Python/WASM/stub/CLI Ruby APIs are added. Public declarations, including doc-hidden raw accessors, enter actual final three-host SemVer/F321 if selected. No release version is chosen.

## Actual mutation/copy call sites and payment limits

| Actual current path | What exists | What is not proved |
|---|---|---|
| Native Paragraph at paragraph.rs:886 and ruby_mut:1105 | Borrows a mutable CT_P and returns &mut CT_Ruby directly | No operation ledger or checked copy reservation accompanies that reference |
| Document::paragraph_mut at document.rs:42373 | Invalidates layout, descends current model | Ordinary mutable API, not a live Source-copy entry |
| DocumentModel::DerefMut at document.rs:8377 and nth_paragraph_in_body:23896 | Real existing Arc::make_mut detaches the document/selected body slot | Existing COW precedent, not proof that a new baseline-pinned Ruby copy has been charged |
| Paragraph::edit_run at paragraph.rs:1262 | Clones selected run, invokes unit callback, checked replacement | Ordinary callback carries no Source operation, so do not impose a new Source-refusal return on it |
| Document::edit_story_paragraph at document.rs:40244 | Snapshot, parse, callback, ContentFragment construction, checked replacement | Later fragment admission does not retroactively reserve an earlier Ruby detach |
| ScopedWordOperation::source_model_paragraph at lower document.rs:6403 | Verifies ingress-frozen owner, admits model, registers fields/properties, clones and normalizes with actual field_work | A private in-operation Ruby detach could carry this actual work, but no current Ruby-specific reservation exists |
| template_paragraph_clone_pairs at lower document.rs:5489 | Walks actual old/new model children and retained raw pointers after a real clone | Sharing Ruby state changes pointer relationships. Baseline-only children must never join those pairs or earn duplicate identity |
| compose_sources/repeat_source at lower document.rs:8387/8409 | Reserve real mapped output copies before byte growth | Their serialized-output demand does not pay a Rust run/property COW clone |

Existing note_model_clone at lower document.rs:69 and Native staging/clone observations around document.rs:8973 are diagnostic counters. They do not reserve work or refuse a copy. Merely adding a counter is necessary observation, not a payment seam. Native clone_for_staging:27699 shares DocumentModel and body payloads already, so a new Ruby Arc would fit that storage organization, but its first actual mutable detachment remains real work.

There are two resource domains, not a universal precharged-mutation rule:

- Ordinary public low-level fields/Native edits already permit allocations and clones without live Source work. document.rs:42373, paragraph.rs:1105/:1262 and DocumentModel:8377 are direct evidence. No mandatory current contract was found that makes a new COW clone in such an ordinary edit require a Source carrier. Its actual copy cost and peak retention must still be bounded by the selected current state and measured. This is not a Source-credit claim, and no later admission is described as retroactive payment.
- A library copy/materialization inside an actual live checked Source operation retains that operation's real existing work/error/identity contract. COW does not waive it. source_model_paragraph:6403 provides an actual operation and original/current registration followed by a model clone. The whole-model clone becomes shallower when Ruby states share, but any later detach in field normalization or a factory remains a distinct real copy. If such a detach occurs, its real existing producer/copy path must carry and account it. Do not count the baseline as another input owner or renew work.

No generic Source-stage Ruby mutation is currently present because the natural Ruby owner itself is still proposed. Immutable Ruby writing needs no state detach, and Native required-property completion is intended before Source freeze. Source normalization that retires a whole overridden Ruby drops a handle rather than modifying its base. These cases must be traced in the prototype before assuming that an in-operation detach exists or declaring a missing carrier a universal blocker.

For any actual Source-stage detach, a private checked entry such as `state_mut_in(&mut self, work: &mut WordOperationWork) -> Result<&mut RubyState>` may be needed to preserve real refusal propagation. No exact whole-state clone reservation method has yet been identified on that work. `reserve_template_text_copy` pays text allocations and source-publication reservation pays mapped emitted bytes. Neither is a general Rust state-clone budget. Source clone-pair maps need the actual current children and their real addresses after COW, never fact.baseline. Existing ordinary clone observations must record the actual deferred CT_R/property clones at the detachment site rather than falsely report zero copies.

Recommendation: COW is structurally feasible and avoids eager baseline duplication under the current ordinary mutation contract. Prefer it for B3 prototype consideration, with private fields/accessor compatibility explicit. Keep only the demonstrated or actually encountered Source-context copy/identity/accounting and peak-growth obligations hard pending, alongside the exact replay comparison. No new numeric allowance, public Source API or universal transitive allocation contract is proposed. If a required Source-stage detach cannot use its proper existing producer/copy path, report that precise path before proposing an amendment. Neither ordinary accessors nor Arc pointer equality may hide it.

## Parse construction without another read

The current typed Ruby reader at ruby.rs:417 receives a captured owner byte slice and builds properties/base/rt. It completes raw property/owner fragments before returning at:524. Its original paragraph caller at text.rs:21746 captures one owned Vec with capture_element and then lends that slice to the reader. The proposed run-owned parser should reuse that ONE capture and actual mapped WordFieldInput, not reparse the saved bytes to build a comparison snapshot.

A concrete private ownership seam in ruby.rs can move that existing capture into the fact on typed success and return it intact on raw fallback:

```rust
enum RubyRead {
    Typed(CT_Ruby),
    Raw(Vec<u8>),
}
fn from_captured_with_texts(
    raw: Vec<u8>,
    word_prefixes: &[String],
    input: Option<&crate::document::WordFieldInput>,
    text_facts: Option<&mut crate::text::WordParagraphTextFacts>,
) -> Result<RubyRead>;
```

This private two-outcome result has real typed/raw parser branches and preserves ownership without a clone-on-fallback or impossible self reference. Existing reading and namespace completion finish before the state is shared. Move parsed fields into RubyState, allocate its Arc, construct the fact with `baseline: Arc::clone(&state)` and `raw: Arc::new(raw)`, and move the already-owned effective scope where available. Arc<Vec<u8>> deliberately preserves the existing byte allocation: converting Vec into Arc<[u8]> can allocate/copy the byte payload and must not be described as a free move. Fact/Arc allocation and any necessary scope copy remain real metadata work. No second XML read, source constructor or deep run clone is needed solely to retain the baseline.

Ordinary and checked constructors still use their existing limits, qualified action/read policy and actual source mapping. Update the real run-owned Ruby grammar/resource paths as already required by B1/A15, not by treating the baseline as a second Ruby. Existing weighted depth and retained raw completion limits do not disappear. Actual parser counters and source-map identities must prove this one-read/move claim on the representative implementation. The private signature, enum and field shape remain proposals, not callable evidence.

## Peak memory and equality lifecycle

At parse/no-op/read, one state allocation is shared by current and baseline, plus fact.raw/scope and Arc bookkeeping. Whole captured raw bytes still require real ownership/storage and source capture work. This option removes the eager second run/property graph from the eager historical R3 snapshot, not all capture memory. Cloning an owner creates no new run graph solely to record a baseline.

The baseline always holds a strong reference. Thus the first mutable state accessor must clone even if only one CT_Ruby owner exists. A no-op mutable properties borrow can incur that clone even when no value changes. Source preservation after it depends on exact value/source comparison, not Arc equality. A later accessor on a uniquely owned detached current state need not clone again. Actual held/staged model clones may keep the current state shared and force another copy on another edit.

For k edited live copies the baseline can remain once while up to k distinct current states survive, plus captured bytes, caller-held old states and transient preparation buffers. Peak memory is not always two states, and old original Field/source Arcs can keep transitive allocations alive. Drop the fact only with its owner and actual remaining shares. Do not erase it on every edit if away/back/source no-op preservation relies on it. No full snapshot is traversed as physical content or granted source credit to cover this retention.

Nested Ruby COW state and nested Field Arcs need the same real weighted ownership/copy analysis. It is unsafe to claim that only the outer state length bounds recursively shared model memory. Actual F28613owner overlay, constructor/clone observations and final quiet-window RSS/timing must account this shape, with no final-measurement dependency cycle. The B4 obligations and positive geometry requirements remain unchanged.

## Semantic equality and exact replay comparison

Use two different comparisons:

1. `CT_Ruby::PartialEq` compares current properties, actual base_runs/ruby_text and actual raw_xml, recursively using the current semantic model comparisons. It ignores source_fact. Layout/cache fingerprints similarly observe the current semantic content and geometry, never the private baseline's history. Equal public current values do not become unequal just because one was captured and the other authored. This equality is never consulted as replay permission.
2. A separate private replay comparison checks current state against every baseline state field and its exact nested retained-source state. Proposed concrete internal signatures are `fn ruby_source_matches(ruby: &CT_Ruby, fact: &RubySourceFact) -> bool` in ruby.rs and `pub(crate) fn ruby_run_source_state_eq(left: &CT_R, right: &CT_R) -> bool` in text.rs. The latter is substantive exact run/Field comparison, not a forwarding alias to PartialEq.

The exact replay comparison must cover CT_R properties/content/extra_xml/encoded positions/alt_drawings. Text/deletion strings, break/special/reference values, raw carrier bytes and positions compare directly. Nested Ruby compares current fields plus its retained fact identity/state. For a nested Field, ordinary PartialEq is insufficient: text.rs:8652 deliberately allows cross-form projection equality and excludes source identity. The source comparator must also compare instruction structure and actual source identities, cached_result/dirty/lock, legacy data/parse/reset/text-default/published/author state, derived_parent_cache, nested encounter order, cached child ranges/fields, all simple/typed/parsed run carriers, annotation ranges, checked payload sizes, ordered paragraph/source_range/normalized_xml/normalized_cache/pending flags and span carrier. FieldSource form, retained bytes/scope/IDs and original facts must match, with nested source identity checked recursively. Model-derived mutable values are checked even if their source Arc is shared. The inert Weak operation receipt is not promoted into authority or semantic equality. Existing field_source_identity_eq:27839 alone checks too little, and Field::is_unchanged:8046 alone is relative to each Field's own baseline, so neither substitutes for this comparison.

This explicit comparison frontier must be kept beside the actual Field type at text.rs:1713 and covered when that type gains a publisher-relevant field. A bounded iterative walk may reuse actual existing work-frontier practice. No recursive unbounded stack or new generic comparison framework is proposed. The exact comparator must itself be measured/accounted, not a hidden deep-copy or byte serialization. In particular it must not serialize incomplete current Ruby merely to decide whether source replay is allowed.

Replay requires BOTH a matching fact and the real current writer's retained-source/owner/namespace/copy admission. A match only chooses the retained lexical candidate. It grants no Original range, generated-input credit, destination permission or expired/sticky recovery. Reuse existing retained-root namespace placement and actual emission/source maps for the captured whole owner, once. Moving to a different parent can still require allowed scope completion or refusal. Never write the fact.raw Vec directly around the existing emission machinery. A mismatch takes checked typed publication or the already agreed unsupported-state refusal. It does not reset the fact, manufacture a new baseline or silently normalize an old unsupported required property.

A no-op mutable borrow and a complete assignment restored to the exact original state may match again. A new semantically equal Field with a different source owner must not match. A generated clone with the same values does not gain Original status. For the old u32 raise domain, raw required-name children, duplicates, Other align, empty/legacy language and incomplete properties, actual read/no-op versus meaningful-edit/refusal behavior still needs A10/A14 proof. Source-preserving raw legacy paragraph Ruby remains at its old physical location, with no typed or exporter bypass.

## Current text needs structural base pieces

The current CT_R::content_text returns &str at text.rs:10007 and has nine textual occurrences including its definition. Actual call lines are8184,8225,8551,8600,8943,8960,10000 and15395, plus the definition itself. This is eight call occurrences plus one definition, not nine callers. It cannot borrow one aggregate multi-run base String. Do not add an owned cached aggregate to CT_Ruby or infer currentness from semantic equality.

Concrete private text proposal in text.rs:

```rust
fn append_ruby_base_text(ruby: &CT_Ruby, output: &mut String);
fn append_run_content_text(content: &RunContent, output: &mut String);
```

The former visits only actual base runs in order, excluding rt, and delegates actual current nested Field policy through the existing current-run append route. The latter handles the Ruby and current complex Field cases substantively and delegates scalar leaves to content_text. CT_R::text is one actual consumer. cached_run_display:8953 and the complex-result builder at15395 are the other concrete consumers, retaining their own Field display and page/column break rules. Their projections are not replaced with one universal literal walk. cached_runs_display_eq:8936 must compare the same structural base pieces without constructing a second aggregate String. Ordinary literal_text/split width remains unchanged and excludes Ruby.

Borrowed segment APIs keep their existing signatures. In cached_display_field_segments:8166 and nested_effective_segments, a Ruby expands to ordered borrowed leaves from its actual base runs, each retaining its real CT_RPr and enclosing/current Field owner. Nested Field leaves use the existing Field selection first. Multiple leaves are valid, not a temporary String reference. Effective segment APIs may use their already supported Cow when their current scalar policy requires ownership. Do not return annotation text or flatten nested geometry into GlyphRun as a supposed layout fix. This is still an uncompiled proposal, and the exact source/work cost of every new Vec/String growth remains due.

Current parent override predicates and ordered owner selection must run BEFORE descending a cache's Ruby pieces. stored_ordered_result is not currentness proof. Parsing a stored raw Ruby or walking every physical cached run would resurrect overridden text. Preserve F349's separate special-character policy and named losses, without treating F358 as that provider.

## Current Field callable inventory and publication boundary

| Current path | Actual access and first validation | Reachable incomplete current Field Ruby? |
|---|---|---|
| Field::new, text.rs:6369 | Takes instruction and scalar text, initializes private cached carriers empty | No typed Ruby input |
| Field::from_raw / from_instruction, text.rs:6405/:6421 | Takes owned typed runs, calls validate_cached_field_runs at6440 before Field installation | Under the proposed new required-property rule an incomplete authored Ruby correctly refuses here. A missing helper is not a contradiction |
| Field::set_cached_runs, text.rs:6485 | Checked replacement validates supplied runs before installing them | Same correct context-free refusal. Caller-owned runs may be edited first, but failed attachment does not create an admitted incomplete live cache |
| set_cached_runs_with_comment_ranges, text.rs:6556 | Validates ranges and runs, then stages/maps the result | No bypass for incomplete Ruby, and annotation ranges cannot supply font context |
| cached_result_runs / cached_result_physical_runs, text.rs:7331/:7359 | Return Option<&[CT_R]>, with actual scalar/current predicates | Immutable cache, no property-clear reference |
| stored_ordered_result, text.rs:7323 | Returns Option<&CT_P> to stored owner, without currentness proof | Immutable and not authoritative current selection |
| cached_result_owner_projection, text.rs:6670 | Returns owned Option<CT_P>, potentially normalizing first | The returned copy can be changed, but no current setter accepts that whole modified owner. Flattening into set_cached_runs is a checked replacement with different ordered-owner constraints |
| cached_field_mut, text.rs:7756 | Returns &mut Field for an actual nested Field, never &mut CT_R or Ruby | Supports instruction/scalar/lock/nested Field changes, not a Ruby property-clear bypass |
| Field public members, text.rs:1713 | instruction/cached_result/dirty/legacy_form are public, all typed/simple/parsed/ordered caches private | Scalar override is reachable, but does not make an old Ruby's property slot mutable |
| Native Paragraph::ruby_mut, paragraph.rs:1105 | Returns &mut CT_Ruby in direct paragraph.rubies today | Not a cached Field Ruby reference. Its proposed run-owned replacement also explicitly enumerates direct paragraph annotations, not Field cache descendants |
| Native Run::add_field_value / Document::insert_field, run.rs:521 / field.rs:642 | Validate complete Field before attachment, insertion stages afterward | No Native deferred-incomplete Field constructor |
| Native FieldRef, run.rs:277-327 | Immutable metadata and display segment reads | No mutable current Ruby handle |

No existing public admitted producer or callback found in this inventory installs an incomplete NEW current typed Field Ruby and then permits a Native save to rescue it before its first validation. RunContent::Ruby is not implemented in current source at all. Every new-variant argument is therefore a proposal, not an actual current semantic failure. The old paragraph-owned Ruby inside caches is a different model, with flattened base runs and no correct physical run-owned annotation reference. Do not use that old shape as proof of a new mutable cache API.

A caller can clone borrowed cached runs or the projected paragraph and mutate the owned copy. Calling the existing checked setter afterward may correctly fail before installation when required properties are missing. The caller has not obtained a reference to the actual Field cache. Native Paragraph::ruby_mut cannot extend its lifetime into that immutable cache or refer to an owned temporary. An iterator over cloned Ruby values would not preserve its `&mut CT_Ruby` contract.

## Imported source and current overrides

Qualified unchanged imported Ruby with missing/legacy required property forms may use the proposed B3 retained-source disposition. That is an explicit read/no-op preservation case, not a fresh missing-default request. No font completion must be inferred merely because a legacy source property is None. A source-preserving read/projection can therefore occur before a later explicit edit without requiring the broad completion hook earlier considered.

Public scalar cache assignments and cached_field_mut child updates are genuinely reachable. Existing effective_display and cached display predicates select current overrides, and normalize_cached_result_owner enforces their actual structured result. They are not Ruby property-clear operations. The required new Ruby scalar-retirement branch in replace_ordered_result_text remains necessary when the new variant becomes text-bearing, but does not prove a current pre-validation incomplete-Ruby failure. That branch is a future A7 implementation discriminator.

The earlier source trace identified early serialization at validate_cached_field_runs:8980 and child normalization before scalar override at6780. A universal mutation contradiction is NOT established for these existing callables. No generic Field-wide completion API is proposed. The existing fresh-layout route at engine.rs:13578 reads effective_display_field_segments and has no demonstrated need to mutate a Field cache's required properties. It is not an earned second consumer for that new generic. Ordinary implicit Ruby painting/default computation remains B2 and can use the same narrow measurement helper without a generic Field mutation API.

## Actual existing Native producer to adapt separately

There is a real typed-copy producer, not a public mutable-cache reference. Native update_fields at field.rs:3406 stages, evaluates and calls update_fields_with_policy:4043. REF with the formatting switch obtains ref_bookmark_runs:17791, which selects current bookmark ranges and calls append_ref_target_paragraph:17688. append_ref_cached_run:17605 clones ordinary actual runs at17680. It may also prepare existing Field cache owners through prepared_current_field:16396. The resulting runs are checked on a candidate by set_cached_runs_with_comment_ranges at4278, and later installed through apply_updates_to_field:21036.

After the future natural RunContent::Ruby change, this SAME producer can potentially carry a fresh pending Native Ruby from a bookmarked body run into the new typed Field result before the checked setter. That reachability has not executed or been fully qualified: current flat paragraph Ruby is not copied as such a run item, existing evaluation calls build_layout_input at field.rs:3191, and bookmark/physical preparation may already serialize/materialize relevant owners. Do not claim an actual current failure or that the full new chain definitely reaches the setter incomplete.

The representative B4 prototype must resolve that exact chain: create/import the bookmark first, make the adopted fresh/cleared Ruby edit afterward without an intervening successful publication, then call REF formatting update. Record first actual producer/write, actual destination context and whether source/fact-qualified explicit or fresh pending properties arrive. If an incomplete NEW Ruby reaches the candidate setter, Native must complete the owned copied runs using that destination's actual context BEFORE calling the existing low-level checked setter. That is a private Native producer adaptation at its real creation point, not a reason to permit invalid low-level attachment or create a universal Field completer. Other current typed update producers, including reference copies/note/comment payloads, need the same actual caller inventory when the new variant is introduced.

## Explicit contextual reset for paragraph and current Field Ruby

Current Paragraph::ruby_mut keeps its actual direct reference contract, and existing immutable Field caches do not become mutable references. To preserve A7/A9/A12 reset/default coverage INCLUDING imported baseline-None, propose one NEW atomic Native contextual operation, generalized in place of the earlier Field-only setter, and a narrow lower complete-property installer. Exact signatures, unapproved:

```rust
impl Document {
    pub fn set_ruby_properties(
        &mut self,
        paragraph: &ContentLocation,
        field_index: Option<usize>,
        ruby_index: usize,
        properties: Option<CT_RubyPr>,
    ) -> Result<()>;
}
impl Field {
    #[doc(hidden)]
    pub fn set_cached_ruby_properties(
        &mut self,
        ruby_index: usize,
        properties: CT_RubyPr,
    ) -> crate::error::Result<()>;
}
```

These are two NEW public Rust methods, including the doc-hidden lower installer. No public Field path/state/guard, trait, generic, flag or persistent reset marker is introduced. Combined with the fresh-cache factory below, there are THREE proposed lifecycle methods total. They are not existing calls, APIs approved under F353 or Python/WASM/stub/CLI additions.

The new operation's finite current-view traversal is distinct from existing direct paragraph rubies/ruby/ruby_mut enumeration. Preserve those existing direct contracts exactly. Resolve ContentLocation to its actual paragraph and then:

- With field_index=None, walk this paragraph's actual accepted run paths in their existing order, resolving controls/revisions through the actual existing accepted owner paths. Visit each run's physical content slots in order. On Ruby, enumerate that owner first, then annotations nested in its rt runs and then in its base runs, each in physical run/content order, matching the physical rubyPr/rt/rubyBase order. Stop at Field content: a Field's result is a separate selection domain, never counted again in the paragraph Ruby ordinal. Raw/foreign lookalikes, deleted/move-source content outside the accepted view and a separate child paragraph are not promoted into this traversal.
- With field_index=Some(index), select the current typed Field in the paragraph's actual current physical/preorder Field inventory, retaining actual instruction nested-source order and current cached-result owner selection. A scalar parent override suppresses superseded cached children. Fields encountered in Ruby base/rt and accepted control/revision runs retain their actual owners. Within the selected Field's actual selected result, use the same run/content/Ruby preorder, including nested rt/base Ruby. Stop at another nested Field. select that separate Field through its own field_index, so Ruby is never counted twice in parent and child domains.

These are current descriptive ordinals, not stable handles or Source identity. RubyPosition, raw item index and direct paragraph Ruby ordinal are not interchangeable. Wrong actual owner/index, unsupported/raw target, locked selected or enclosing current Field, or a scalar-hidden Ruby refuses before font work, without mutation. Some nested instruction Field/cache shapes may not be physically typed/selected by the present projection machinery, so the actual selector must prove membership rather than invent an index into a borrowed scalar display.

Native lookup and the lower Field installer MUST use one actual selected-owner/Ruby traversal and actual contexts. Existing accepted_run_paths/accepted_run, current cached owner preparation and exact typed content slots are shared primitives, not proof that a cross-crate recursive selector already exists. No such fully callable shared selector has been demonstrated within this three-method candidate inventory. That is a concrete B4 prototype/API-seam obligation: if sharing it requires another public helper or a changed installer signature, revise the exact inventory before approval rather than silently add a fourth method, duplicate divergent selection or expose raw mutation. No extra public selection API is selected here.

The operation does substantive work rather than forwarding:

1. Clone the document's staged candidate and resolve the actual paragraph plus optional Field/current-result domain through existing checked selection. This occurs BEFORE changing any Ruby property. Original complete or B3-qualified imported state can therefore be projected without the new edit's incomplete-property refusal. Preserve existing errors from that selection and do not load fonts when no target exists.
2. Borrow the actual selected Ruby and its real outer run/paragraph/table context from that stable candidate, resolving each nested rt/base outer run context at its actual owner. Make a detached Ruby state candidate, install the caller's requested properties Option only on that detached candidate and run the shared B2 completion helper there. The None REQUEST resets all required values even if the retained baseline is already None. Some preserves explicit components and fills its missing components under the existing adopted policy. No raw required-name duplication or old-domain shortcut.
3. For field_index=None, install only the resulting complete Some properties on the selected actual paragraph-view Ruby in the staged owner, using the same traversal and COW mutation boundary. For Some(index), pass ONLY the resulting complete CT_RubyPr to the narrow lower Field installer. It resolves the same still-current selected ordinal, stages its actual Field, validates the complete properties and updates only that Ruby's state. It marks/rebuilds the actual ordered owner through the existing work/source-map/identity machinery without replacing wrappers, annotation ranges or unrelated cache content. It recomputes/invalidate current metadata according to real output, even though text may be unchanged. A paragraph/source copy used only for lookup cannot become the live owner or provide extra input credit.
Before installation, an explicit Some request whose complete candidate is exactly source-equivalent to the same selected old owner may take its established no-op/source-preservation path, with no font load or invented schema rejection of unchanged old legacy values. A None REQUEST cannot take that shortcut merely because baseline properties are None: it explicitly requests recompletion. A genuinely changed candidate retaining unsupported legacy values uses the reviewed meaningful-edit refusal policy. None of these equalities grants Source authority.

4. Perform normal checked source/publication/reopen and commit once. Any scope/work/required-property/font/owner failure discards the candidate and preserves live document/handles. There is no newly installed persistent reset flag or live incomplete Field interval: the clear request exists only on the detached computation candidate. The paragraph and Field branches both perform actual context/materialization/transaction work, not a forwarding wrapper. No formatter/user callback is added or repeated.

This carries explicit intent without the hypothetical universal before-first-validation hook for property clear. It does NOT prove the narrow lower installer exists or that its Source/maps/copy/cache path is correct. The current getter and installer must agree on traversal without manufacturing owner identity from equal values. Noncontiguous ordered owners and context-bearing nested Ruby are hard prototype obligations. A raw source-only Ruby may refuse typed edit only under the already reviewed unsupported-owner boundary, not an invented new public input restriction.

Fresh field construction remains distinct: callers can supply complete explicit Ruby properties before Field::from_instruction/from_raw/set_cached_runs, while an incomplete context-free low-level constructor correctly refuses. A positive Native default-completion route for NEW Field cached Ruby needs a NEW contextual factory, because existing insert_field takes a Field that has already passed construction. To retain that A12 positive without pretending the low-level rejection is a defect, propose this exact additional Native operation for review:

```rust
impl Document {
    pub fn insert_field_with_cached_runs(
        &mut self,
        position: &StoryRunPosition,
        instruction: FieldInstruction,
        form: FieldForm,
        cached_runs: Vec<CT_R>,
    ) -> Result<()>;
}
```

It resolves the checked actual destination/style/table/outer context, stages the document and completes only the owned prospective cached runs before invoking Field::from_instruction. It then inserts the complete Field through the existing staged physical-boundary installation and commits once. For this NEW factory, define error order as existing structured instruction/form validation first, destination/path validation second, current context and required-property completion third, and existing complete-cache attachment/installation checks fourth. Existing constructor/setter/insert_field APIs keep their old order unchanged. Exact precedence, nested invalid operands, malformed non-Ruby payload and font-failure contrasts must be prototyped, never described as an attachment bypass. Complete explicit inputs take the ordinary no-font route. This factory performs actual context/materialization/transaction work, not only forwarding. Its consumer is the promised Native fresh cached-Ruby authoring route, not an imagined layout Field-mutator. This is a third proposed public Rust method when combined with the clear operation and narrow lower installer. No Python/WASM/stub/CLI addition is selected.

These methods are a concrete candidate API inventory needed for the distinct positive new-default and clear paths. They are not existing calls, approved surface or a claimed minimality proof. INT and a nonauthor must review the actual public scope and prototype before selection. If a smaller operation demonstrably covers both complete lifecycle cases while preserving actual ordered-owner/Source/error behavior, replace this candidate explicitly. Do not silently waive either positive or invent an incomplete Field that existing constructors cannot produce.


For explicit scalar cache replacement after the new variant exists, replace_ordered_result_text must retire the whole selected Ruby content item, including its annotation, and insert requested scalar text once by the existing replacement rule. Current text.rs:12275 replaces only Text/Tab/Break, recurses Field and preserves other items at12380. Keeping a text-bearing Ruby in that final other arm can defeat the requested accepted_text equality. Remap raw boundaries with the real existing table, preserve unrelated raw/nontext owners and keep nested held-owner refusal. This is a future A7 discriminator, not a newly executed current failure. It does not apply to ordinary explicit base editing or raw unselected Ruby.

## Consumer map

| Consumer/publisher | Actual existing route | Required F358 disposition |
|---|---|---|
| Core parse/write | ruby.rs CT_Ruby reader/writers, text.rs run/paragraph reader/writer | Ruby under actual Word r, owned base/rt, ordered required properties, raw unsupported whole owner |
| Source grammar/resource | lower document admitted_word_child:1485, WordOwner walks, source constructors/clone pairs and Field emission | Remove wrong p/fldSimple child admission, add correct run/rt/base roles and physical ranges, inherited scopes, actual paid bytes |
| Ordinary/accepted text | CT_R.text/literal_text, CT_P accepted paths and Native Document/Paragraph/Run | Base once, annotation excluded, physical outer index and separate base-edit axis, deleted view excluded |
| Native Ruby operations | paragraph.rs:1081/1095/1100/1105/3112/3117, Run.items | Actual references/types and ordered owner selection, new descriptive position/factories, no duplicate paragraph storage |
| Split/insert/remove | Paragraph.split_run/remove_run, lower split/insert_unwrapped/remove_runs_core | Whole owner stays together, ordinary offsets exclude Ruby base, explicit checked base split, invalid/partial-owner operation atomic |
| Clone/move/import/template | Document insert/remove/clone/move content, fragments, rich merge and template lineage:823 | Correct destination run grammar, physical scopes/order and cache/source roles, no stale flat span reindex |
| Controls/revisions/hyperlinks | Their current actual CT_P/CT_R owners and accepted/tracked view | Same Word run parent, owner-local iteration, accepted ins/moveTo versus deleted content, no arbitrary ancestor grammar |
| Fields and current cache | Field.from_raw/set_cached_runs/current owner projection/ordered result and source rewrite | Current parent override wins, child result order retained, no raw physical blind walk or stored-cache resurrection |
| Layout/fingerprint | engine old span branch13127, fingerprint10093, measurement18064/ruby_inline_item18204 | Inline typed item once, actual outer/base formatting, required-default helper, signed extents, invalidation after every semantic edit |
| HTML/Markdown | Existing HTML emitter and markdown reference/ordinary/code branches | Add actual Ruby variant disposition. Recommended HTML semantic ruby/rt with escaped children, Markdown base-only until F345, no hidden core repair in F345 |
| RTF/ODT/EPUB/plain/CLI | Existing explicit RunContent matches and delegated writers/text | Base once in reading order, annotation not silently inserted into ordinary text. Existing loss diagnostics policy retained |
| Search/redaction/selection | Native/current model text and source maps, raw XML redaction Ruby boundary | Base-only matches at correct actual source, no cross-rt/base concatenation, no wrong outer literal edit or annotation loss |
| Bindings | Existing Python/WASM text/run/export/save and CLI calls | Actual same-input installed/built invocation, no new Ruby authoring/position class exported there |
| Plain/fast/refusal paths | Native paragraph_is_plain:9384/plain_picture_free:13075 and bibliography/field predicate31592 | Ruby remains nonplain and unsupported operations keep refusal, not a wildcard allowing new content |

HTML recommendation is a chosen representation, not prior evidence: emit escaped base and rt as semantic inline ruby, preserving child formatting through existing emitter. Existing HTML-import unsupported-element policy is not silently expanded into a Ruby authoring API or claimed annotation roundtrip. Its actual diagnostics/base behavior must be recorded. Markdown's compile adaptation emits base once only, F345 later adds BASE (ANNOTATION) with both CommonMark judges. No annotation reading-form punctuation is introduced into core plain text, RTF or ODT by this provider.

Every read projection must select actual current accepted results. In particular explicit parent Field cache overrides, ordered results and typed versus raw fallback remain authoritative. Ruby base/rt children do not become an exemption from nested Field/source work. Existing F349 special-character losses stay separately attributed and cannot be silently waived or promoted to F358 success.


Direct physical run indices, accepted ordinal paths, direct paragraph Ruby ordinals, Field-local Ruby ordinals and raw-inclusive Run.items enumeration are separate coordinates. All actual lower/Native consumers must use the right one. R2 CONSUMER-REFERENCES.json discovers textual matches in30Rust files, not30semantic consumers: unrelated numbering base_start and surname labels are excluded. Current SOURCE-PINS.json re-pins that inventory without making historical runtime artifacts current.

Python has no direct Ruby class/method/stub in inspected source. Its fast plain predicate destructures the old paragraph rubies field and must test the actual new variant. Existing Document.text/text_report/to_html/to_markdown/to_bytes/save and paragraph/run behavior still require installed runtime checks. WASM get_text/to_docx_bytes/to_html/to_html_fragment/to_markdown delegate current Native and require same-input built invocation. No new Ruby binding type is selected.

The HTML emitter recommendation is semantic escaped ruby/rt with child formatting. Native HTML import has no Ruby/rt typed branch at its existing block/inline dispatch: unsupported visible elements keep content/text with diagnostics and can expose annotation as ordinary fallback. Do not claim Ruby roundtrip or silently expand importer scope. Core Markdown, RTF, ODT, EPUB and ordinary text remain base-only under their actual diagnostics/escape rules. F345 alone supplies BASE (ANNOTATION), including the ASCII space, through its own completed-provider tests and both CommonMark judges. No raw exporter parser or F349 credit.

Redaction treats ruby/rt/rubyBase as span boundaries, not annotation exclusion. Preserve annotation-only surface redaction where the current API reaches it, while never joining 'sec' in rt with 'ret' in base into a false 'secret'. Ordinary reading/search is base-only, but source redaction keeps its broader surface contract. A base search hit must select the actual nested source item, never call outer Run.set_text and destroy annotation/neighbors. Actual selection/inverse edits and source offset/held-handle proof remain required.

## Behavior contracts and evidence

| Contract | Exact disposition | Evidence and blocker |
|---|---|---|
| Physical owner/base edits | Actual Word run content, owned base/rt, physical outer index and checked separate base axis | Current fault observed, exact proposed API B1 unbuilt |
| Required/default properties | Native staged completion shares bounded deterministic measurement with layout, preserves explicit fields | Original missing children proven, context/numeric helper B2 unverified |
| Complete imported domain | Retain current explicit read/no-op geometry and raw source, expose signed type/migration/refusal choices | All old u32/legacy states B3 hard blocker, no clamp/raw fallback waiver |
| Current Field/cache/source | Actual emitted owner and parent/ordered override wins, every paid copy and role retained | Actual publication ordering/constructor B4 unproved |
| Export/binding | Base once ordinarily, selected HTML policy explicit, F345 owns Markdown annotation | Consumer inventory inspected, actual clients/judges/installed union pending |


Ordinary low-level mutation may allocate under its present Rust error domain, with real clone/peak cost observed. Actual live Source operations retain their checked identity/work/sticky error paths. A current value equal to baseline is not origin membership, and a saved no-op does not authorize a foreign destination. Native staging commits once, preserving live state/handles on failure. Context-free new incomplete Ruby/Field attachment refuses, while qualified imported no-op source stays in its declared preservation domain.

## API inventory and compatibility

Every declaration below is proposed until source prototype and independent review. Current CT_Ruby has public properties/ruby_text/base_start/base_end/raw_xml and base_range, CT_P has public rubies, and RunContent has no Ruby. Existing Native paragraph methods return real direct references. Field cached results are private borrowed/read-projected carriers, not a mutable Ruby handle. None of the new operations is presently callable.

| Surface | Exact candidate change and migration |
|---|---|
| RunContent | Add exhaustive public Ruby(CT_Ruby), a breaking downstream exhaustive-match change. Implement every current match explicitly. |
| CT_P | Remove public rubies and its flat-span clone/reindex assumptions. External literals migrate. |
| CT_Ruby | Remove base_start/base_end/base_range. Make current state private with owned base/rt and retained source fact. Public direct properties/ruby_text/raw_xml and literal construction break. Use Default and the eight exact accessors in the COW section. base_runs is a proposed accessor, not a new public Vec field. |
| CT_RubyPr | hps_raise changes from Option<HalfPoint> to Option<i64> half-point count. Widen old unsigned counts, preserve complete old read/no-op domain and only the reviewed signed/type/edit policy. Other fields retain their exact types. |
| Eight COW accessors | properties, ruby_text, base_runs, raw_xml, properties_mut, ruby_text_mut, base_runs_mut, raw_xml_mut have the exact signatures above. Ordinary mutable access stays infallible. Doc-hidden raw methods still count as new public Rust methods. |
| Existing Native Ruby surface | Keep Paragraph.add_ruby/rubies/ruby/ruby_mut and ParagraphRef.rubies/ruby signatures and true-reference lifetimes, with direct physical run/content ordinals. Legacy p-owned Ruby becomes raw, an explicit behavior change. |
| Base position/edit surface | Proposed RubyPosition, two ruby_position methods, RunRef base getter, Run mutable base factory, Paragraph checked base split and content-index-bearing RunItemRef::Ruby are exactly as above. RunItemRef is currently non-exhaustive, unlike RunContent. No forwarding RubyRef wrapper. |
| Three Ruby/Field lifecycle methods | Proposed Document.set_ruby_properties, Field.set_cached_ruby_properties and Document.insert_field_with_cached_runs have exact signatures/defaults/current-selection/error/transaction rules above. All three are NEW, including the doc-hidden lower installer. No universal Field generic completer. |
| Geometry coordination | Proposed public doc-hidden rdocx_layout::engine::complete_ruby_properties has seven actual borrowed/context arguments above. Its real consumers are Ruby painting and Native contextual completion, not two Field-mutator instantiations. |
| Internal state/parser/comparators | RubyState/RubySourceFact/RubyRead and private exact source comparison remain concrete existing-file mechanisms, not public Source APIs or general model frameworks. Their declaration/struct privacy still has explicit public construction consequences. |
| Bindings/version | No direct Python/stub/WASM/CLI Ruby surface addition. Existing delegates/handles require actual runtime/build checks. All actual Rust removals/additions/behavior changes enter the final three-host SemVer union/F321, without choosing a version here or hiding surface under F353. |

No signature-preserving alias may expose a false paragraph base range. No pointer or coordinate promises durable identity. A smaller demonstrably complete Field lifecycle API can replace the candidate only by an explicit contract revision, preserving all promised new/default/clear/ordered cases. The explicit Native transaction handles same-value None reset intent as a candidate contract. Its actual paragraph/Field shared selection, implementation, Source/error behavior and independent approval remain B2/B3/B4 proof gates, not supplied by these accessors.

## Acceptance criteria

| ID | Concrete input/operation | Required output/refusal | Local discriminator and pending boundary |
|---|---|---|---|
| A1 | Fresh Native author and supported run-owned import | Actual expanded parent Word r, rubyPr/rt/base ordered and all five required properties with required vals | Independent structural observer, valid and deliberately wrong p/missing-child controls, actual prototype pending |
| A2 | Mixed L/R, two Ruby items, outer rPr/attrs and positioned foreign child | Each base visible once in actual item order, actual outer properties/source untouched, no double paint | Known text/item vector and exact retained byte spans, not reopen-only |
| A3 | Existing paragraph ruby read/mutate methods | Actual references and direct ordinals, correct owner-local RubyPosition/content_index | Actual new public client compile/API test, no copied temporary CT_R |
| A4 | Base edit/split and ordinary outer set_text/split/remove | Correct one base changes, annotation/other Ruby/L/M/R preserved. Old flat-index misuse cannot claim a base edit | Checked factory wrong-kind/index,0/interior/end Unicode split, unchanged-on-error |
| A5 | Whole copy/insert/move/clone/remove and incompatible partial relocation | Run grammar and source ownership preserved, no duplicate sidevector, incompatible actual state refuses atomically | Existing public operations with compatible positives, actual destination type checks |
| A6 | Hyperlink/ins/del/move/control/table/header/note owners | Correct actual run parent and accepted/tracked view, no annotation/base duplication or scope leak | Retained11shapes plus new correct-source author/edit/save/reopen cases |
| A7 | Simple/complex Field result, ordered child caches and parent overrides | Selected current result supplies Ruby/base once. Parent literal override hides old child, no stale source resurrection | Same input evaluate/update/serialize/export/reopen through actual current-cache APIs |
| A8 | Implicit defaults at11/13.5/24 and style change before save | Required missing properties complete from current context with declared HalfPoint truncation | Current three historical geometry vectors motivate actual expected deltas, fixed probe unperformed |
| A9 | Explicit complete geometry, mixed fonts and partial clear | Explicit fields unchanged, clear resets only missing, current styles used before materialization, saved/reopened deterministic agreement | Existing qualified explicit digest continuity plus labelled implicit/heterogeneous deltas |
| A10 | Signed, zero/large/legacy properties and numeric boundaries | Entire old explicit domain retained under read/no-op, valid negative signed geometry uses both extents, unsafe new/edited publication refuses | B3 prototype mandatory, no current negative application failure claim |
| A11 | Language/scripts/default/empty and required order | Actual field fallback/und policy, no ambient guess, explicit values retained, correct cardinality/order | Source policy plus independent byte/schema-subset assertions, no full schema claim |
| A12 | None/partial properties and low-level new Ruby/Field attachment | Native contextual completion or exact checked context-free refusal, no missing required output | Actual publication ordering/atomicity with Field current-source facts, B4 pending |
| A13 | Plain/HTML/Markdown/RTF/ODT/EPUB/CLI and search/redaction | Base in reading order once, annotation consumer disposition explicit, source selections never edit neighbor/rt accidentally | Actual public/delegated calls and exact source text, F345 annotation not credited |
| A14 | Unsupported legal payload, math/foreign owner, legacy p source | Complete raw preservation with original scope, no raw exporter/layout bypass or silent legacy migration | Valid opaque no-op/malformed-refusal and qualified typed positives |
| A15 | Source original/current/generated/foreign/expired/sticky and resource exhaustion | Correct constructors/actual copy demand, no new input from equality/raw wrapper, failure remains sticky | Actual F286/source controls on composed new source, not historical controller credit |
| A16 | Current bindings/handles/fingerprints and mutation/read/save/reopen | Held snapshots stay frozen where specified, fresh current text/geometry/cache observes correct Ruby and invalidation | Actual installed Python and built WASM final invocations, local Native held/fresh controls |
| A17 | External Ruby client and compatibility inventory | Exact new/removed types/fields/methods/variants and migrations compile intentionally, no hidden fourth F353 API | Local external Rust compile plus final three-host strict union/F321 |
| A18 | Native application and final renderer/sample acceptance | No repair on qualified saved author/import, explicit cases unchanged and intentional new/default outputs labelled | Final Word/native/external/source/hash49/risk riders pending, never re-record49 |

All A rows remain unperformed fixed/prototype acceptance. Old public probes establish Base faults/controls only. The structural observer proves only the listed qualified parent/order/cardinality/attrs, not all OOXML schema rules or Word behavior.

## Test matrix and meaningful mutants

| Case | Required contrasts | Wrong implementation rejected |
|---|---|---|
| Actual run owner | Fresh/valid imported, p-negative, aliases/default/rebound/foreign/math | Fix only writer, type by local name or secretly migrate legacy input |
| Mixed/multiple | L-R with two Ruby/outer rPr/raw attrs/intervening items | Duplicate owners, flatten base ranges, leaked outer properties or reorder/drop raw XML |
| Editing axes | Physical outer index versus Ruby content/base index, raw items before Ruby, nested accepted path | Run.items enumeration used as content index, wrong base/annotation edited, false flat range |
| Base split |0/interior/end/out-of-range Unicode, annotation and sibling base runs | Whole outer replacement, annotation loss, non-atomic partial edit |
| Contexts/current caches | Hyperlink/revision/control/field/table/related owners, parent override and ordered result | Direct-only parse, stale child cache or unrelated physical walk |
| Defaults/geometry |11/13.5/24, explicit and partial, font/style change before/after materialization, empty/hidden/heterogeneous base | Arbitrary11pt/raise, rounded6.75 to7, missing required properties or stale defaults |
| Numeric/imported states | Negative signed boundaries,32767/32768/u32MAX,0/empty/Other and unsupported unit strings | Clamp/cast, lost old explicit geometry, silent invalid new output |
| Source/publication | Original/current/generated/foreign/expired/sticky, unknown/malformed source, actual paid copies | Generated equality becomes Original, source-work bypass or cleared refusal |
| Lifecycle/format | Read/edit/clear/save/reopen/export/search/redact and whole copy/move | Core repair hidden in Markdown, annotation concatenated into ordinary text, source offsets stale |

| Mutant | Required killer |
|---|---|
| M1 | Keep paragraph Ruby writer or omit Run parser. A1valid authored/imported text/structural parent fails |
| M2 | Retain paragraph sidevector/flatten owned base. A2mixed two-Ruby item/text/layout count fails |
| M3 | Merge outer properties into stored base or ignore them entirely. A2/A9different outer/base/rt formatting fails |
| M4 | Interpret raw item enumeration/old base_start as model content index. A3/A4raw-before-Ruby and L/M/R edit fails |
| M5 | Split/move whole outer owner when only a base selected, or accept invalid index. A4/A5atomic source/annotation controls fail |
| M6 | Read stored Field child despite parent override or lose ordered Ruby. A7same-input current-cache vector fails |
| M7 | Skip required child/default completion or recompute explicit properties. A1/A8/A9 structural and explicit continuity fail |
| M8 | Round annotation size or use fixed11pt/raise. A8/A9odd-halfpoint/style/heterogeneous cases fail |
| M9 | Cast/clamp signed/legacy raise, omit lower extent. A10signed baseline and old-domain source/geometry fail |
| M10 | Pick cultural language or ignore actual language slots/clear semantics. A11script/default/empty controls fail |
| M11 | Treat unknown legal RubyContent/attrs as modeled then drop them. A14whole raw source equality fails |
| M12 | Omit Ruby from source/constructor/resource walks or renew budget. A15actual known/generated/foreign/sticky/copy controls fail |
| M13 | Keep old fingerprint/fast plain predicate. A16held/fresh geometry/text after base/rt/property mutation fails |
| M14 | Emit annotation into all plaintext or fix import only in exporter. A13plain text/source and core import controls fail |

Mutants are future obligations, not inferred kills. Compile errors are not semantic RED. Equivalent variants require proof and an actual discriminator. Invalid setup, resource/profile/source mismatch and externally unqualified geometry are not GREEN.


Additional named rows within those same A-IDs: no-op state borrow and away/back source comparison, same semantic value/different Field IDs, baseline/current initial Arc sharing and first detach, k held edited copies/peak retention, no extra parser read for fact capture, direct baseline-None reset intent, required-name raw child/duplicate/unit strings, nested Ruby in base/rt, actual outer/base style precedence, complete explicit no-font control, ordinary versus Source-stage copy paths, current Field clear/new-cache operations, REF typed-copy timing, full current/parent override scalar retirement and no invented mutable FieldRef. These supplement the14 named mutants and do not turn any unperformed row into evidence.

## Test plan

Add tests only inside existing lower text/ruby/layout test modules and existing Native integration_test.rs/regression_test.rs. No new tests file/binary, module, crate or feature. Name Native regressions fx358_run_owned_ruby_keeps_physical_items_and_base_edits and fx358_ruby_publication_completes_required_current_properties. Use actual existing public operations and checked producer paths, not extracted helpers as acceptance.

Design prototype first requires a coordinated source lease, exact claim/export/source/configuration identity and exclusive target. Prove representative author/import/mixed/Field/public factories/materialization/COW/exact-source-comparison/explicit signed-domain cases before approval. This phase does none of those operations. Actual implementation then ports assertions to its real unmodified Base for semantic RED and existing controls, implements reviewed changes, runs scoped GREEN/meaningful variants/exact restore and freezes for a different independent microscope author. Base semantic RED must use existing public authoring/import/text/save operations and independent XML assertions that compile without any new variant, field or factory. New API/migration clients are fixed-source typing tests, not Base semantic failures. A removed-field or missing-method compiler error cannot substitute for the original parent/base/property defect. External Rust compile clients belong to private scratch or the existing compatibility harness, not a new shipped module/test binary.

Local commands will be actual scoped cargo test --locked --offline --jobs2 for the earned existing rdocx-oxml Ruby/text, rdocx-layout geometry and rdocx integration/regression filters, plus check/fmt/strict changed-crate Clippy/prose/adapters. Capture exact argv/cwd/manifest/target/producer/outcomes. No broad whole binaries per worker. External client tests cover the new Rust API/migrations, including intentional compile breaks for removed ranges. Source/resource tests exercise actual writes and whole required consumer boundary, not constant counters at function entry.

A genuine LOCAL provider checkpoint for F345 requires explicitly approved local A1-A17 proof applicable to the actual source, all mandatory nonexternal controls, source/compatibility reconciliation, independent0defects0smells0nitpicks microscope, source-bound scoped checks and exact integrated ancestry/policy. It cannot be granted while B1-B4 or explicit-domain/source acceptance is unverified. Final application/installed binding/full Native/source/performance/hash/compatibility riders remain named debt and final plan/ledger completion waits for them. Design approval is not provider done.

Before final source measurements, re-pin the F28613owner overlay against actual integrated Ruby changes and run affected focused Source/resource proofs. Only then execute final NativeAll/PythonAll/RSS/timing in the quiet window on the final source. Do not run/require final measurements to unblock this design, read held historical worktrees, relabel an old72/143controller as new composition or share targets. All actual Native Word16.115, font/render oracle, installed Python/WASM, CI, hash49 and three-host riders remain final pending obligations. F345 consumes only actual completed F337/F358, with BASE (ANNOTATION) its own subsequent change.

## HLD impact

- docs/hld/04-opc-and-packaging.md: replace incorrect p/flat-span Ruby mechanism with run-owned base/rt/source grammar, schema sequence/required properties, supported typed/raw boundary, explicit legacy/imported-state and source/resource rules.
- docs/hld/08-rendering-spec.md: replace span painting with actual run content and shared bounded default measurement, document deterministic context, HalfPoint truncation, explicit geometry continuity, signed extents and intentional implicit/heterogeneous/newly visible deltas.
- docs/hld/10-bindings-spec.md: exact Native methods/new descriptive base coordinates/split/factories and Rust compatibility migration, base-only text/binding exposure and per-export consumer policy. Keep F345 reading notation separate and current binding APIs unchanged.

HLD14 size/dependency stays as registered unless INT reconciles an actual scope change. Documentation describes implemented intent only after actual proof, not this candidate's missing source facts. No release/version/baseline change is part of drafting.


HLD04 must explicitly replace the incorrect sibling/flat-span statement at1808-1826 and reconcile the retained-Ruby paragraph at2886-2901 with private current/baseline sharing, exact source comparison and the genuine unchanged Source work policy. Do not retain contradictory claims that current Ruby has the old public flat fields or that private facts create authority. HLD08 must state the positive-box continuity condition and hard explicit-vector preservation decision, not falsely claim all positive inputs are algebraically unchanged. HLD10 must list all exact selected public field/type/variant removals/additions, COW accessors and any approved new three-method Field lifecycle surface. They remain draft proposals until actual proof/review.

## Risk routing

| Trigger | Added reading and mandatory proof |
|---|---|
| Public API/compatibility | Exact external Ruby client/types, old flat edits migration, three-host union and F321, every doc-hidden public item counted separately from F353 |
| Parser/serializer/multiple owner contexts | HLD04/HLD06 and pinned SDK particles, parent/qualified namespace/order/cardinality, unknown raw preservation and creation/move/clone/split inverse transitions |
| Layout/numeric/defaults/font shaping | HLD01/HLD08, deterministic fonts and actual source-bound geometry, negative/tie/bounds/partial reset and explicit continuity, no ambient save scan |
| Cached/current projections/shared behavior | Actual current Field/cache and every mutation/fingerprint publisher, same-input evaluate/update/export/save/read and held/fresh assertions |
| Source/resource/bounded completion | Actual F286 constructors/role/copy accounting, qualified parent/raw/scoped producers, generated/foreign/sticky and no full-layout-on-save work bound |
| Bindings/export/search/redaction | Actual Native/Python/WASM/CLI delegates and source selection, installed final checks, annotation never leaks into ordinary base-only text |

## Hash harness

Never re-record49entries. Existing explicitly qualified Ruby geometry digests are retained where the new physical owner has equivalent supported explicit properties. Newly visible valid imports, corrected fresh author structure and quantized/default/heterogeneous outputs are intentional labelled behavior deltas with independent review and actual evidence. No unexplained digest change is waived. If a final49sample unexpectedly changes, stop and explain it under the standing no-rerecord ruling. No current harness/native output result is claimed.

## Unproved B1-B4 gates

| Blocker | Concrete proof still required before approval |
|---|---|
| B1 physical owner and public editing | Natural Run Ruby parser/writer, complete qualified parent/order/mixed/raw owner and all move/clone/split/source remaps, current physical/accepted/raw-item coordinates, exact Native/COW/migration clients, real nested Ruby geometry/typing boundary without input reduction. |
| B2 context/default/geometry | Actual shared outer-before-base style resolver and narrow deterministic component measurement, one pass-local embedded/bundled manager, empty/hidden metrics, align/language/dirty semantics, finite/truncated signed/generated bounds, explicit paragraph/Field reset-intent transaction and exact explicit positive geometry preservation or separately reviewed delta. No full pagination on save. |
| B3 imported/source/COW | Complete old u32/zero/Other/empty/raw-unit/duplicate/legacy read/no-op and meaningful-edit/refusal domain, one-capture move plus same initial Arc, exact comparator versus semantic equality, no-op/away-back and same-value reset intent, true ordinary clone/peak cost and every ACTUAL Source-stage detach's existing copy/identity/error path. Baseline is never a physical/source owner or extra allowance. |
| B4 actual Field lifecycle | Demonstrate new explicit Native clear/new-cache routes and narrow complete-property installer over actual selected simple/complex/noncontiguous/nested owners, locked/current overrides and scalar whole-Ruby retirement, REF copied-run timing, old checked low-level refusals and actual first-error/order/Source/cache/copy/held/fresh/reopen behavior. No universal mutable-cache contradiction or unearned second layout mutator. |

These are precise unperformed mechanism/backend/compatibility obligations. Headers, plausible signatures, two planned consumers or source-derived equations do not close them. If any cannot preserve the complete accepted explicit/source/clear/grammar scope, record the exact contradiction and obtain explicit INT and nonauthor contract disposition before implementation, without narrowing the workload or calling a legal payload invalid.

## Open questions

Stable Q-F358-1..10 continue as recommendations, not central findings or approvals:

| ID | Active recommendation and pending disposition |
|---|---|
| Q-F358-1 | Natural RunContent Ruby with one COW current base/rt owner, remove CT_P sidevector/ranges. B1 required. |
| Q-F358-2 | Exact physical RubyPosition/content-index/factories/checked base split above. No false persistent coordinate identity. External source migration required. |
| Q-F358-3 | One concrete narrow layout/Native geometry helper and real shared style chain, with actual deterministic manager/context proof. |
| Q-F358-4 | Missing components reset from current context, materialization explicit until clear. Explicit set_ruby_properties(None) conveys same-value imported None reset for paragraph or Field, with ordinary equal-value assignment remaining no-op. Actual implementation/independent review is B2/B3/B4 hard. |
| Q-F358-5 | Option<i64> retains old u32 plus legal signed raise, exact source/domain/refusal and signed extent/positive continuity proof, no clamp. |
| Q-F358-6 | Actual three language slots, explicit empty shadowing and und fallback, current source/domain and numeric/length proof. |
| Q-F358-7 | Semantic HTML with explicit importer diagnostics, ordinary/base exporters base-only and F345 reading form separately. Preserve annotation-only redaction/no cross-boundary match. |
| Q-F358-8 | COW current/baseline same initial Arc replaces eager snapshot. Exact source comparison separate from semantic equality and actual authority. Preserve full imported/raw/legacy domain. |
| Q-F358-9 | Concrete proposed Native paragraph/Field reset transaction and new-cache factory plus lower complete installer, actual REF producer adaptation. No generic universal Field completer. B4 hard. |
| Q-F358-10 | Actual final F28613owner local source composition before once-final quiet-window campaigns, no dependency cycle or old evidence relabel. |

Q-F358-1a physical/accepted/raw coordinates, Q-F358-3a outer-aware metrics context, Q-F358-8a source/raw required slots/COW, Q-F358-8b explicit reset transaction versus ordinary same-value no-op, Q-F358-9a exact Field operation/backend and Q-F358-7a importer/redaction are subordinate closure items under those same obligations. No new outside finding is asserted or registered. INT owns central intake and future adoption, another actual author owns independent review.

## Implementation checklist

- [ ] INT adopts/revises exact compatibility, API, numeric/default and exporter recommendations, with all consumers acknowledged.
- [ ] Coordinated source lease and authenticated exclusive prototype tree/target, actual representative B1-B4 proof and expected intentional deltas.
- [ ] Independent contract review by another actual author, then INT approval. This designer cannot independently review its own F358 plan.
- [ ] Actual normal claim/start/source policy, real Base semantic RED/control outcomes and exact current source/configuration pins.
- [ ] Reviewed existing-file implementation, all affected parser/writer/consumer/source/binding matches and explicit migration tests, listed HLD updates.
- [ ] Scoped GREEN, meaningful mutants/restoration, external Rust client and independent code microscope until0defects0smells0nitpicks.
- [ ] Formal genuine LOCAL integration checkpoint if earned, unblocking F345 only through actual source ancestry.
- [ ] Final F286/source/Native/Python/Word/WASM/font/hash/CI/three-host union and final delivery ledgers. No release, push or baseline shortcut.

## Contract closure

This coherent r6 candidate preserves all original acceptance and final riders while replacing obsolete preferred mechanisms. Its active proposals are one physical run-owned COW Ruby, exact source comparison separate from semantic equality, structural base text pieces, bounded shared component defaults, scalar whole-Ruby retirement and three concrete Ruby/Field lifecycle methods. Eight COW accessors, three Ruby/Field methods and all other exact public breaks/additions remain proposals. Actual current APIs and future proposals are separated above.

No Source prototype, fixed GREEN, signed/native geometry result, current source/backend qualification, independent review, design/API approval, LOCAL provider completion or final acceptance is claimed. B1-B4 all remain hard. Existing original runtime failures and setup errors remain at their exact custody identities, never erased or promoted. Only private candidate/provenance files were written. The normal synthesis phase ends at its accompanying HANDOVER, returning all ownership/control to INT.

## INT coherent revision6 draft adoption

The INT fully read all623candidate lines and HANDOVER083c409e, following full
R3/R4/R5 mechanism and handover reads. Original canonicalR2 and every private
revision are durably preserved before this coherent replacement. All18original
A-ID rows and14named mutant rows remain byte-exact, with explicitQ-F358-8b
clarifying reset intent instead of an impossible same-value mutation inference.

Adopt COW current/baseline sharing and exact source comparison, structural base
text, actual parent/Source ownership, bounded shared component completion and
the concrete proposed Native lifecycle direction for prototype consideration.
Withdraw the eager deep baseline and universal generic Field completer as
preferred mechanisms. Ordinary mutation has no invented universal Source
precharge requirement. Actual checked Source operations retain their real work,
identity and sticky-error policy, with no new quota or Source capability.

This is not API, design or implementation approval. All public field/type/
variant removals, eight accessors, base editing, component helper and three
lifecycle methods remain proposals. If the required shared cross-crate current
Ruby selector needs another real public seam or signature, revise this inventory
explicitly before approval. Do not fabricate a private cross-crate call or force
a three-method count at the expense of actual selected-owner correctness.

Representative source must prove all B1-B4 and A1-A18obligations before
independent different-author contract closure and approval. Existing current
canonical342/360/364/365-adjacent work must be re-pinned, never copied over from
an old whole prototype file. Preserve all explicit/imported/legacy/signed/
nested/current/clear/error/resource/Source/binding/export/geometry/full-final
requirements and all49baselines. No historical result is promoted to new-source
GREEN. HLD intent is implemented only after actual source proof.
