# F-X358, Place ruby under its actual run owner and retain its imported base text

**Status**: draft
**Sprint**: S96.1
**Size**: L
**Depends on**: none
**Test gate**: regression

Normal design by Codex agent /root/contract_337, adopted as canonical draft by the INT after reading both handovers and the full candidate. Earlier FEASIBILITY and checkpoint evidence remains unchanged. The private phase wrote no product, Cargo, probe, target or canonical status/commit. The INT adopts the listed directions for prototype consideration, without approving public types, APIs, geometry or unverified source policy. B1-B4 remain hard approval blockers and a different actual agent must review this contract.

## Problem

Current CT_P/ruby.rs incorrectly stores ruby as a paragraph sibling with flattened base runs and base_start/base_end. Fresh public authoring publishes ruby under p and omits required rubyPr. Valid imported run-owned ruby survives raw save but loses its base from current text. A parent wrapper patch alone neither fixes mixed physical ownership nor supplies required properties. F358 owns the core model, publication, base text/editing and layout. F345 separately consumes its actual completed provider for Markdown's BASE (ANNOTATION) reading form.

Preserve the physical outer run, outer properties/attributes, mixed neighboring items, each annotation's own base/rt runs and all unmodeled bytes. Do not store duplicate physical owners or retain lying flat ranges to preserve a signature. Breaking lower Rust structure/index contracts are explicit. Existing Native paragraph ruby method signatures remain available, with the precise indexing and migration below.

## Spec reference

- docs/hld/14-development-backlog.md:9861-9875, F358 L/no dependencies/regression and Q-S961-INT-78/80, plus F345 at9707-9717.
- docs/hld/04-opc-and-packaging.md:1803-1829 currently states the incorrect paragraph ownership and typed/raw boundary. Lines2627 and2861-2874 describe nested owner/resource/capture rules that must compose with actual Ruby constructors.
- docs/hld/08-rendering-spec.md:3162-3181 describes annotation/base measurement, baseline, distribution, base-only extraction and explicit geometry. Its flat span description must change with ownership.
- docs/hld/10-bindings-spec.md, existing paragraph/run edit, text/export and checked publication contracts. F345's canonical draft explicitly depends on actual F337/F358 and chooses BASE followed by ASCII space and parenthesized annotation, with empty cases separately defined.
- [SDK Ruby remarks, view3.0.1](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.ruby?view=openxml-3.0.1) identify run parents, not p. WordprocessingML r is the implemented route. Math r is a separate grammar and remains explicitly unsupported/preserved here.
- SDK release v3.0.1 commit77bd9e991740fe4f2efb4fc1c8f85c91de3cf2ac, immutable [WordprocessingML schema JSON](https://raw.githubusercontent.com/dotnet/Open-XML-SDK/77bd9e991740fe4f2efb4fc1c8f85c91de3cf2ac/data/schemas/schemas_openxmlformats_org_wordprocessingml_2006_main.json), SHA-256b29e60a07afc3e0a4695eecca6c2a7a35070eb81f53a2f11033c6df6f946212b,1852316bytes.
- Same commit's immutable [generated particle source](https://raw.githubusercontent.com/dotnet/Open-XML-SDK/77bd9e991740fe4f2efb4fc1c8f85c91de3cf2ac/generated/DocumentFormat.OpenXml/DocumentFormat.OpenXml.Generator/DocumentFormat.OpenXml.Generator.OpenXmlGenerator/schemas_openxmlformats_org_wordprocessingml_2006_main.g.cs), SHA-256145e7fb557b25e3b4a7924f9867ee5fbf7c58a4b34aed43b4759360d5dc99971.

The exact generated Ruby particle requires rubyPr, rt and rubyBase once each, in that order. RubyProperties requires rubyAlign/hps/hpsRaise/hpsBaseText/lid once each in sequence, with optional dirty last. Their val attributes have their own required validators. PhoneticGuideRaise at generated lines32699-32731 uses Int16Value. HpsMeasureType at10892-10929 has Office2007 numeric2..3277 and a later UInt32/unit-string union. Do not invent3277 as a universal font-size maximum or call legal unit strings off-schema. LanguageId at32741-32775 requires val with maximum84characters. SDK-PIN.json and SDK-GENERATED-PARTICLES.json retain the exact identities/cardinalities, not guessed absent Occurs defaults.

This pins structural/numeric rules, not Word behavior or full schema validation of a saved package. Additional legal RubyContent payloads include wrappers/fields/control/custom XML. The proposed typed only-runs child boundary is a model limit, not a statement that other legal payloads are invalid.

## Current source and actual evidence

The immutable custody HANDOVER was read first at s961-f358-feasibility-codex-1/HANDOVER.md. Existing FEASIBILITY/CANDIDATE-CHECKPOINT, raw sources, outputs, SDK files and SHA256.json remain unchanged.

Current source hashes are ruby.rs5b8e46db8906c8a40b99fbb4c4a759a56867ae43ffb5ba534ef820d4ad6a2e21, lower text893dc32e01eeef901e235f57334c9f2031ef5c3b373366359e06e37d17a1cfbf, Native paragraph0346648860ff22a0f37f6ab830ead67379ac903069a2e4d46af2fa73ea9c4b7a, run73d631cabd37b8a05b35aaafc7afe34da93f9cf0c0e47a2ad9c6d0843a319fd9, layout engine d8bdf35196a489855f7e7458f055ec2b865f3497aca9c6b228e2c688fd5bbd7f and run_properties06428c148e4032f0ede58ef8dd0c316729a5a45744a5a8589ea15ff3b00dccfb. Re-pin actual current source before prototype and claim, rather than applying an old whole file.

The parent public probe and this agent's11import shapes/authoring/split campaign use authenticated initial F343 prototype libraries, not final current Native. Relevant Ruby/text/paragraph sources match the canonical source boundary. Valid run, alias, hyperlink, accepted insertion, inline control and simple/complex field-result imports retain XML but omit BASE from current text. Mixed L/R/two-Ruby source omits both bases while retaining other text. Deleted content stays excluded. Legacy paragraph-sibling input produces BASE and one typed annotation. An attribute-bearing Ruby remains opaque. Outer properties/producer attributes/order retain expanded identities, not a claimed byte-verbatim/schema/native result.

Actual authoring outputs LBASER and old range1..2. Base split offset2 produces old range1..3 without text change. Saved source remains p-owned and lacks rubyPr. Executable6b36078c and loga2657183, full hashes in RESULT.json, have actual compile/child0 with source guards. One earlier scratch compile failure is retained without semantic credit.

The separate deterministic layout campaign has three nominal default cases11/13.5/24pt. It observes base/annotation/raise11/5.5/9.625,13.5/6.75/11.8125 and24/12/21pt. Actual executablea756c326/logd7d5ea0e and compiler/child0 are in GEOMETRY-RESULT.json, with a separate initial field-name compile error retained. These are existing qualified observations, not new runs, timings or an actual fixed geometry result. All dependencies from those campaigns were released and no current target availability is assumed.

## Dependency readiness

No formal dependencies, as registered. F345 cannot approve/claim until the actual F358 contract/provider closes and later completes with its required integrated LOCAL evidence. Actual F337 is the other F345 provider. F349's pending field-display work, F353/F362 current Source changes and F334 namespace work are neighboring source, not implicit formal prerequisites. Before editing any shared projection, acknowledge current approved contracts and affected workers through INT and re-pin sources. Add a demonstrated dependency only through normal central reconciliation, never a private bypass or an invented completed provider.

F286 Source/resource overlay must compose with the resulting actual source. Its final NativeAll/PythonAll/RSS/timing are not prerequisites for F358 design/local implementation, preventing a measurement cycle. No held F286 worktree is read. Historical worker56a40621/m21ab1c4906/m22focused evidence and all13owner identities keep their original boundaries, never new-source credit.

## Approach

Use existing ruby.rs/text.rs and existing Native/layout/export files only. Add RunContent::Ruby(CT_Ruby). CT_Ruby owns properties, ruby_text:Vec<CT_R>, base_runs:Vec<CT_R> and existing retained inner children, with actual source facts kept only by the qualified source machinery. CT_R retains outer rPr, root attributes, mixed content, positioned unknown children and source order. Remove CT_P.rubies, CT_Ruby.base_start/base_end/base_range and every flat-span remapper/fingerprint assumption. Do not copy outer rPr into base rPr or hide outer facts in CT_Ruby.raw_xml.

Explicit lower Rust breaks are a new exhaustive RunContent variant, removed public CT_P field, removed CT_Ruby range fields/method, added owned base_runs and changed struct-literal construction. Preferred signed-raise proposal below also changes CT_RubyPr.hps_raise's Rust type. Any private retained-source fields actually required by prototype make external struct literals unavailable and require an explicit Default-plus-field-assignment migration. Their exact shape is not silently approved now. No new public opaque source accessor is selected.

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

Low-level Field cached-base editing uses existing Field.cached_result_runs, a cloned actual selected run and Field.set_cached_runs(Vec<CT_R>)->Result<()>, with the existing checked parent transaction. FieldRef gains no invented mutable Ruby handle. Incomplete low-level new Ruby requires explicit properties when that context-free setter validates attachment. Native current publication completes only the actual selected emitted owners before any newly introduced incomplete-property writer refusal, while preserving existing Field error ordering. This source/current-cache ordering is a hard prototype gate.

These additions/variant and semantics are real public Rust compatibility changes even if doc-hidden. No Python/WASM Ruby authoring/position/base-edit method, new stub type or CLI Ruby command is proposed. Existing binding text/run/save/export calls must execute against the changed core, including installed Python and WASM checks. Do not hide these items in F353's unrelated API count or select a version now. The final three-host union/F321 includes every actual public addition/removal/type change.

## Parse, source and preservation contract

Move typed recognition/publication to qualified Word run content. Keep rPr before run content and exact mixed Ruby/text/raw order. A typed Ruby writes exactly rubyPr,rt,rubyBase in schema sequence. No paragraph-owned wrapper, duplicate base output or reordering of neighboring raw content. Update lower admitted_word_child, source constructors, WordOwner resource/copy walks, namespace frames, source predicates and Field result paths at the same physical parent. Equal local names in foreign or math namespaces do not authorize Word typing.

Existing only-runs supported RubyContent remains the typed boundary until independently proved expansion. Unsupported legal wrappers/content, attribute-bearing Ruby/unsupported property syntax and unmodeled lexical data remain one whole raw owner. Do not parse opaque bytes again through an exporter or layout shortcut. Preserve unknown/unsupported producer source bytes and their original scopes, with only existing necessary capture namespace completion permitted. No claim that preserving a raw owner makes its unsupported base/annotation visible.

Legacy p-owned Ruby remains whole raw at its existing physical location on no-op save, without silent migration into an r. It is not admitted as a new correctly typed owner merely to retain a false span. Its changed former typed projection/index behavior is an explicit compatibility consequence requiring reviewed tests, not a schema-valid fixture. Existing qualified complete-property geometry controls are recreated through correct new Native authoring/imported run owners and must retain geometry. Any former legacy-input visibility/geometry expectation in actual tests requires explicit classification before approval, never deletion or a hidden baseline update.

Do not lose currently parsed explicit properties when the representation changes. Read, no-op preservation, meaningful edit and checked refusal are separate. Current source-backed unsupported owners must retain whole raw XML without a second mutable physical owner. If exact source-aware distinction requires a private retained fact, prototype must name its concrete layout, producer, baseline equality and metered copies before approval. A boolean unchanged flag, value hash, part name or raw_xml misuse is not proof. B3 remains blocking until this works for the complete old domain below.

## Required properties and numeric/default policy

Native publication completes missing required properties only on its private staged current candidate. Partial Some properties retain every explicit field and fill missing fields. properties=None resets all missing values from current publication context. Clearing one optional property means reset that missing component, not omit a required XML child. Successfully published/reopened materialized values are explicit stored values. Later style changes do not silently reset them. Callers request contextual recompletion by clearing the desired field/whole properties again.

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

Signed layout uses true signed offset r=halfpoints/2. With base ascent/descent Ab/Db and annotation At/Dt, top=max(Ab,r+At,0), bottom=max(Db,Dt-r,0), height=top+bottom, base baseline=top and annotation baseline=top-r. A negative raise places annotation below the base and grows lower extent as needed. Do not convert back to unsigned or clamp it to0. Positive qualified existing cases retain their geometry under this formula. No current negative Native/Word failure or successful new signed rendering has been executed.

Missing language uses actual CT_RPr.language/language_east_asia/language_bidi resolved from current styles/outer/base. Select the existing actual font/script slot: East Asian prefers east_asia then language, complex script bidi then language, Latin/high-ANSI language. No selected nonempty value yields explicit neutral und. An explicitly empty inherited selection also yields und rather than reviving a shadowed default. Generated values must be XML-safe and at most84characters. No cultural guess or claim of full BCP47 validation. Preserve explicit Ruby language values with their current spelling, including existing empty/legacy states on no-op, and classify out-of-domain meaningful edits under B3.

| State | Read/no-op | Assignment/clear/publication | Geometry/compatibility obligation |
|---|---|---|---|
| Complete supported explicit properties | Preserve every field and retained source | Explicit edits stay explicit, None component resets only missing data | Existing qualified geometry unchanged |
| Fresh properties=None or partial | Not a missing-data validity certificate | Native fills actual missing required fields, low-level context-free publication refuses incomplete | Declared quantized/default geometry change |
| Legal negative signed raise | Typed signed value under proposed new type | Preserve valid signed value, no unsigned conversion | Actual negative baseline/lower extent prototype due |
| Parsed legacy raise above32767, zero/large numeric sizes, Other align or legacy language/property spellings | Preserve all current explicit states/source and prior geometry, not silently drop | New/edited unsupported state needs exact checked refusal or existing preserved-source disposition, never invented normalization | B3 exact full-domain source/read/edit proof blocks approval |
| Legal unsupported unit strings/children/attributes | Whole raw owner, no speculative typed conversion | Unchanged stays raw, unsupported edit retains existing refusal/preservation | No base extraction/render promise for opaque owner |
| Legacy p-owned Ruby | Whole raw at original location | No automatic move or typed flat-range compatibility | Explicit old projection/index compatibility delta must be reviewed |

B3 includes current zero/u32MAX HalfPoint states, align Other, missing/duplicate properties and source variants, not merely the easy positive i16 subset. Retaining a full numeric value in i64 is necessary but insufficient source preservation proof. No waiver of existing qualified explicit geometry is granted by this table.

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

## Behavior contracts and evidence

| Contract | Exact disposition | Evidence and blocker |
|---|---|---|
| Physical owner/base edits | Actual Word run content, owned base/rt, physical outer index and checked separate base axis | Current fault observed, exact proposed API B1 unbuilt |
| Required/default properties | Native staged completion shares bounded deterministic measurement with layout, preserves explicit fields | Original missing children proven, context/numeric helper B2 unverified |
| Complete imported domain | Retain current explicit read/no-op geometry and raw source, expose signed type/migration/refusal choices | All old u32/legacy states B3 hard blocker, no clamp/raw fallback waiver |
| Current Field/cache/source | Actual emitted owner and parent/ordered override wins, every paid copy and role retained | Actual publication ordering/constructor B4 unproved |
| Export/binding | Base once ordinarily, selected HTML policy explicit, F345 owns Markdown annotation | Consumer inventory inspected, actual clients/judges/installed union pending |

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

## Test plan

Add tests only inside existing lower text/ruby/layout test modules and existing Native integration_test.rs/regression_test.rs. No new tests file/binary, module, crate or feature. Name Native regressions fx358_run_owned_ruby_keeps_physical_items_and_base_edits and fx358_ruby_publication_completes_required_current_properties. Use actual existing public operations and checked producer paths, not extracted helpers as acceptance.

Design prototype first requires a coordinated source lease, exact claim/export/source/configuration identity and exclusive target. Prove representative author/import/mixed/Field/public factories/materialization/explicit signed-domain cases before approval. This phase does none of those operations. Actual implementation then ports assertions to its real unmodified Base for semantic RED and existing controls, implements reviewed changes, runs scoped GREEN/meaningful variants/exact restore and freezes for a different independent microscope author. Base semantic RED must use existing public authoring/import/text/save operations and independent XML assertions that compile without any new variant, field or factory. New API/migration clients are fixed-source typing tests, not Base semantic failures. A removed-field or missing-method compiler error cannot substitute for the original parent/base/property defect. External Rust compile clients belong to private scratch or the existing compatibility harness, not a new shipped module/test binary.

Local commands will be actual scoped cargo test --locked --offline --jobs2 for the earned existing rdocx-oxml Ruby/text, rdocx-layout geometry and rdocx integration/regression filters, plus check/fmt/strict changed-crate Clippy/prose/adapters. Capture exact argv/cwd/manifest/target/producer/outcomes. No broad whole binaries per worker. External client tests cover the new Rust API/migrations, including intentional compile breaks for removed ranges. Source/resource tests exercise actual writes and whole required consumer boundary, not constant counters at function entry.

A genuine LOCAL provider checkpoint for F345 requires explicitly approved local A1-A17 proof applicable to the actual source, all mandatory nonexternal controls, source/compatibility reconciliation, independent0defects0smells0nitpicks microscope, source-bound scoped checks and exact integrated ancestry/policy. It cannot be granted while B1-B4 or explicit-domain/source acceptance is unverified. Final application/installed binding/full Native/source/performance/hash/compatibility riders remain named debt and final plan/ledger completion waits for them. Design approval is not provider done.

Before final source measurements, re-pin the F28613owner overlay against actual integrated Ruby changes and run affected focused Source/resource proofs. Only then execute final NativeAll/PythonAll/RSS/timing in the quiet window on the final source. Do not run/require final measurements to unblock this design, read held historical worktrees, relabel an old72/143controller as new composition or share targets. All actual Native Word16.115, font/render oracle, installed Python/WASM, CI, hash49 and three-host riders remain final pending obligations. F345 consumes only actual completed F337/F358, with BASE (ANNOTATION) its own subsequent change.

## HLD impact

- docs/hld/04-opc-and-packaging.md: replace incorrect p/flat-span Ruby mechanism with run-owned base/rt/source grammar, schema sequence/required properties, supported typed/raw boundary, explicit legacy/imported-state and source/resource rules.
- docs/hld/08-rendering-spec.md: replace span painting with actual run content and shared bounded default measurement, document deterministic context, HalfPoint truncation, explicit geometry continuity, signed extents and intentional implicit/heterogeneous/newly visible deltas.
- docs/hld/10-bindings-spec.md: exact Native methods/new descriptive base coordinates/split/factories and Rust compatibility migration, base-only text/binding exposure and per-export consumer policy. Keep F345 reading notation separate and current binding APIs unchanged.

HLD14 size/dependency stays as registered unless INT reconciles an actual scope change. Documentation describes implemented intent only after actual proof, not this candidate's missing source facts. No release/version/baseline change is part of drafting.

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

## Open questions and hard closure gates

The standing user instruction allows INT recommendations to be adopted without another user question. These IDs continue the candidate's decisions, not new central findings or approved APIs.

| ID | Criteria | Recommendation | State |
|---|---|---|---|
| Q-F358-1 | A1-A7/A17 | RunContent Ruby with owned base_runs, remove CT_P sidevector/range API and keep physical outer indexing | Adopted INT direction, actual public shape/migration prototype required |
| Q-F358-2 | A3-A5/A17 | RubyPosition/content-index-bearing RunItemRef, two base factories and checked Paragraph base split, no forwarding Ruby wrapper/Run fallible split | Preferred reduced API after actual edit_run callback inspection, unapproved prototype |
| Q-F358-3 | A8/A9/A11/A12 | Native missing-property completion and fresh layout share narrow actual measurement, embedded/bundled current context, no full pagination | Adopted direction, reduced helper signature and bounded context B2 pending |
| Q-F358-4 | A8-A12 | Missing values reset from current context, materialized values become explicit, exact truncation/nonfinite/bounds/empty/hidden policy | Preferred full policy, actual numeric/geometry proof pending |
| Q-F358-5 | A10/A14/A17 | Option<i64> raise retains old u32 plus signed i16, signed layout and exact source-backed legacy read/no-op versus meaningful-edit refusal | New explicit compatibility recommendation, B3 hard blocker, not an approved type change |
| Q-F358-6 | A11 | Actual three CT_RPr language slots, selected nonempty context else neutral und, preserve explicit old states | Source facts verified, actual current/default/materialization control pending |
| Q-F358-7 | A13 | Semantic escaped HTML ruby/rt, core Markdown/base exporters base-only, F345 alone adds BASE (ANNOTATION) | Recommendation, exact existing importer diagnostics/exposure/source scope must be verified before approval |
| Q-F358-8 | A1/A10/A14 | Preserve legacy p-owned/unsupported complete owner raw without migration/bypass, classify every former explicit projection expectation | Source/geometry compatibility B3 required, no implicit acceptance waiver |
| Q-F358-9 | A7/A12/A15 | Complete only actual emitted current Ruby owners before new writer refusal, preserve parent overrides/Field error order/roles | Current-cache/publication B4 hard blocker |
| Q-F358-10 | A15/A18 | Reconcile actual F286 overlay locally before final quiet-window measurements, no final-gate dependency cycle | Sequencing recommendation, all actual composition/final checks pending |

B1: representative natural owner/public edit/source prototype and complete consumer inventory. B2: actual bounded Native/layout completion/font/language/numeric helper and exact API signature. B3: complete currently parsed explicit/imported/legacy source, geometry and edit/refusal compatibility, including the u32 range and raw states. B4: Field/current/ordered/parent cache and Source/resource publication ordering. These must all close before approval. A filled template or proposed method signature is not callable evidence.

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

The full core ownership, exact caller/index/API migration, required-property/default/units/signed-imported-state, current-cache/source, exporter/binding and final qualification scope is retained. Concrete candidate methods and actual consumers are named, with unapproved signatures and hard unresolved B1-B4 proof explicitly visible. No lower/source API or measurement helper is declared implemented. No Ruby source prototype, actual fixed GREEN, signed geometry result, independent review/approval, LOCAL provider completion or final acceptance is claimed. This read-only normal phase ends at new full-design-HANDOVER.md.

## INT draft adoption

The INT adopts the natural ownership and reduced checked-edit direction, bounded contextual completion, explicit whole-domain signed-raise/source migration and consumer dispositions for prototype work under the standing user instruction. This is not approval of the proposed helper/API/type or permission to narrow imported states. In particular B3 must prove complete existing explicit geometry and source preservation before any new checked edit/refusal contract is approved. B1-B4 require actual representative source, concrete callable clients and independent review. No source slot, completed provider, final gate or version selection is created by this documentation adoption.
