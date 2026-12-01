# F-X387, Track supported run formatting changes within protected owners

**Status**: approved
**Sprint**: S96.1
**Size**: L
**Depends on**: F-X386
**Test gate**: regression

## Problem

Q-S961-INT-139 registers intake C10/C16/B15/B16. This is an intentional expansion of comparison support. The existing formatting diagnostic and original-biased result outside the qualified support domain are public behavior, rather than a newly discovered failure of the diagnostic API. The pinned PR450 head is `d3c5dc4e793273af0879cb3b19e3884e925df657`. Intake MATRIX and PR body hashes are recorded in INPUT-PINS.json and the canonical readiness packet. Contributed claims are not a current RED result.

Two current shortcuts prevent direct run formatting publication. In comparison.rs:18065-18095, the equal-content complex-paragraph branch diagnoses run differences, invokes child controls, discards their returned XML and republishes original source. At :20009-20029, the default Run control child branch similarly diagnoses properties and republishes the original run. Word and Character take a different attributed path at :15356/:19986. Their existing granular publication must retain its emitted-run cardinality and source cuts.

The canonical protected-formatting readiness packet is documentary discovery. Current F386 shipping source is integrated at c408eebeff00e7d3d0f6c2db376108d99bd750a1, with the actual eight-operand compared_run_xml signature below. Root records formal F386 LOCAL completion at ec9856f2 after F402 integration and applicability. All provider final acceptance riders remain due. This metadata disposition does not qualify F387 support. Ordinary characterization2 records actual current public errors and separate unresolved structural frontiers, detailed below. No F387 implementation, support GREEN or new product RED is claimed. Provider completion is the separate actual Root disposition, not inferred from this proposal.

## Spec reference

- docs/hld/03-architecture.md, operation-local value and source authority at :7-21. Model equality cannot establish XML ownership.
- docs/hld/04-opc-and-packaging.md, comparison source-span patching near :2102 and Checked Word operation source ownership near :2494. Retained opaque source and actual parent scope govern publication.
- docs/hld/10-bindings-spec.md, revision inspection near :3118, Accept/Reject at :3256, comparison options and original-biased unsupported behavior at :3276-3315.
- docs/hld/12-testing-strategy.md, Test taxonomy near :320, regression, round-trip, native and installed qualification.
- docs/hld/14-development-backlog.md, F-X387 at :10432-10448, including all C10/C16/B15/B16 acceptance scope.
- .claude/plans/F-X386-design.md, approved three-state property provenance, Q183 compositor, Q184 selected consumers, and genuine LOCAL provider gate.
- .claude/skills/differential-testing.md, Composition and discriminating fixtures and Compatibility facts and oracle provenance.

## Approach

### Qualified support domain and compatibility choice

Track a real non-ignored supported modeled CT_R property delta when existing comparison alignment supplies a unique actual original and edited physical source owner in compatible protected content. Cover hyperlink and bookmark paragraphs, inline content controls, cached Field result runs, and separately witnessed VML and DrawingML textbox result owners. Existing nested table, control and related-story recursion remains authoritative. A matching string, model ordinal, relationship id or equal virtual Field does not establish a physical owner.

The supported properties are exactly the direct modeled CT_RPr slots consumed by the existing F386 modeled-property writer. There is no new property grammar, style resolver or revision kind. An effective formatting difference inherited solely from a stylesheet, theme or document default is not materialized into direct run properties. A direct modeled rStyle delta follows the existing direct-property writer only where both documents retain the same style-definition authority required by the existing comparison package policy. Existing package/style incompatibility checks still run. An unknown or opaque-only delta retains the existing source-biased policy and diagnostics actually earned by that policy. Do not create a diagnostic from an unobserved effective-style guess.

A supported tracked delta uses one qualified rPrChange per actual emitted CT_R property owner, through the F386 compositor. Current supported slots and modeled presence come from edited properties. Original root attributes, unsupported children and QName dependencies remain original-owned. Prior properties remain the actual original source. For both-present roots with differing opaque children, track the supported edited delta and retain the original opaque payload, with the existing residual diagnostic. Never replace the original opaque root wholesale with the edited one. Parent pPr, bookmark/hyperlink/control envelopes, content-control properties and raw shell boundaries are not new revision domains.

Successful supported-only publication must not emit the former claim that all formatting was retained. Mixed supported and unsupported deltas may yield both a genuine rPrChange and the existing residual diagnostic. Outside this domain retain existing diagnostics, no-op behavior and refusals. Do not turn every unqualified equal-text pair into a new refusal. A checked source contradiction inside an admitted publication is an atomic error, not permission to invent source or silently downgrade a failed writer.

This deliberately changes output and Accept semantics for previously diagnosed qualified formatting-only cases. Public signatures, options, enums, diagnostic types and resolution selection remain unchanged. Record the output behavior in F321's three-host SemVer union. No blanket support promise is made for every lexical difference in rPr or every malformed protected structure.

### Exact caller changes and sequencing

Use existing files and private callables. No new trait, module, feature flag or public API is needed. The provider signature below is the actual integrated F386 signature at current comparison.rs:25855. Formal F386 LOCAL is recorded complete by Root. Recheck the claimed Base ancestry before implementation, retaining the provider final riders:

```rust
fn compared_run_xml(
    original: &CT_R, edited: &CT_R,
    sources: [Option<&RunSource>; 2],
    selection: Option<RunSourceSelection<'_>>, location: &str,
    destination_parent: &NamespaceBindings,
    metadata: &mut Metadata<'_>, diagnostics: &mut Vec<ComparisonDiagnostic>,
) -> Result<String>;
```

1. In compare_complex_paragraph's equal-content, no-Field shortcut at :18065, retain the existing SourceMetadata::paragraph_contains_fields checked read and paragraph-formatting diagnostic policy. Preserve the existing matched control traversal and errors before introducing fallible run-property publication. Keep the returned child-control XML rather than discarding it. Each control is compared exactly once through compare_control, using its existing original source acquisition and compare_control_from_xml checks at :19481-19542. Stage each returned replacement and its actual leaf publications locally. Do not call the shared paragraph-control census afterward and compare the child a second time.
2. After the old child checks succeed, derive the original paragraph source and actual modeled run spans using the same source machinery as the existing complex path at :18110. Qualify each supported delta using the actual paired RunSource entries from the two SourceSnapshots, structural/raw boundary admission, and each source's parent bindings. Publish each qualified whole physical run through F386. Retain untouched runs and original pPr bytes. For unqualified differences retain the old run diagnostic and source. Do not use zip equality as the source witness.
3. Rejoin run replacements and staged control replacements against the original paragraph's direct physical child ranges. Validate actual span cardinality, disjointness and source correlation before mutation. Use existing replacement/source-child machinery and splice_leaf_publications with the actual combined ordered ranges and child leaf vectors. Preserve raw gaps, zero-width field boundaries where applicable, and original physical child order. Never patch an edited parent or infer an unobserved span from an ordinal. Since the shortcut excludes Fields, virtual Field mapping is not introduced here. If a child correlation needed to apply a new successful result is contradictory, refuse atomically after the old child checks. Build only a staged String before package commit.
4. Maintain diagnostic order as paragraph, run order, then child-control order. Stage child diagnostics locally while the old child checks execute. Append them after the final run residual diagnostics. Do not replay checked reads or child comparisons to recover ordering. Existing revision allocation within children remains single-pass. New run revision ids may follow those child allocations and remain allocator-owned unique ids, with no promise of an invented semantic ordering by numeric id.
5. In compare_control_content's same-content SdtContent::Run branch at :20009, call F386 for an admitted supported delta with both actual sources, current destination_parent, existing selection policy and location. Keep Field dispatch before this branch. Keep uses_attributed_run_path before both. Preserve original-source fast return for equal unchanged runs and existing source-biased residual behavior. Text-different runs still use paired_run_replacement.
6. Preserve compare_granular_paragraph, coalesced_granular_alignment and compare_control_runs_with_options grouping. Transport actual emitted Field intervals at both granular-control callers and the regular complex-paragraph publisher through the single shared paragraph-control policy specified below. Verify that all existing F386 callers, including these granular ones, pass actual paired property_sources for cloned/merged units and the selected raw/typed ranges, rather than trying metadata.run_source on a clone address. This is provider composition verification, not a second F386 implementation.

The staged paragraph operation must retain Metadata leaf state transactional behavior already used by surrounding comparison calls. On error, package commit and caller-held documents remain unchanged. Do not add persistent state or caches. If an implementation cannot stage the new outputs while preserving these existing leaf/error contracts, stop before implementation acceptance and register the concrete mechanism gap under the standing INT ruling.

### Granularity and real owner cardinality

Default granularity is Run. Explicit Run has the same behavior. uses_attributed_run_path at :15356 additionally selects attributed handling for Word, Character or existing ignore modes. Count actual emitted property owners after existing alignment, not virtual models or original input runs.

| Source-qualified fixture, no ignore flags | Run/default | Word | Character | Source-derived explanation |
|---|---|---|---|---|
| One hyperlink or bookmark paragraph run, text `one two`, direct bold to italic | 1 | 1 | 1 | Existing granular paragraph whole-run equality path at :15444 emits one whole run per paired physical source |
| One inline-control run, text `one two`, direct bold to italic | 1 | 3 | 7 | Control alignment at :20180 uses compact_word_text=false. Word fragments are `one`, space, `two`, and Character has seven scalar units |
| Two distinct inline-control physical runs `A` and `B`, each changed | 2 | 2 | 2 | Each actual physical source contributes its own emitted owner. Do not merge across an owner cut |
| A control with unchanged direct modeled properties | 0 | 0 | 0 | A diagnostic tuple is not the revision collection |

These are literal planned expectations derived from current source at :16999-17065/:17929/:17990/:20347. They are not actual test observations. Every emitted fragment retains the original pPr context, original opaque property authority and namespace dependencies, plus the exact selected content source ranges. Word and Character ordinary formatting and text-plus-format behavior must retain existing counts. No universal coalescing path or compact_word_text change is authorized. Ignored whitespace, tabs and breaks retain existing Preserve/Drop actions, so their counts are explicitly fixture-specific rather than copied from the no-ignore table.

For Fields, count physical result-run publications, never one per virtual Field. A single actual cached result run `A` has one changed owner in each mode. Two distinct physical result runs `A` and `B` have two. Q-S961-INT-194 fixes the source-shaped shared Begin/End and mixed-result inputs below before approval. Internal instruction/form changes keep existing refusal/replacement policy and are outside this property-only expansion.

### Q194 shared Field fixture grammar and owner map

Use a minimal document with Word namespace `http://schemas.openxmlformats.org/wordprocessingml/2006/main` and `xmlns:x="urn:rdocx:fixture:opaque"`. Each body has one paragraph, original/edited package graph identical, no existing revision, no ignored story and no style definitions. The following are literal paragraph children. O is `<w:rPr x:note="original"><w:b/></w:rPr>`. E is `<w:rPr x:note="original"><w:i/></w:rPr>`. Expand O/E as XML, not text nodes. Each edited input changes only the indicated result property roots from O to E. All outside boundary text and properties remain unchanged. This avoids pretending that a shared physical run's property assignment affects only one of its children.

SB, shared Begin:

```xml
<w:r><w:t x:note="prefix">L</w:t><w:fldChar w:fldCharType="begin"/></w:r>
<w:r><w:instrText> PAGE </w:instrText></w:r>
<w:r><w:fldChar w:fldCharType="separate"/></w:r>
<w:r>O<w:t>A</w:t></w:r>
<w:r><w:fldChar w:fldCharType="end"/></w:r>
```

SE, shared End:

```xml
<w:r><w:fldChar w:fldCharType="begin"/></w:r>
<w:r><w:instrText> PAGE </w:instrText></w:r>
<w:r><w:fldChar w:fldCharType="separate"/></w:r>
<w:r>O<w:t>A</w:t></w:r>
<w:r><w:fldChar w:fldCharType="end"/><w:t x:note="suffix">R</w:t></w:r>
```

MX, mixed cached-result owners with pure markers:

```xml
<w:r><w:fldChar w:fldCharType="begin"/></w:r>
<w:r><w:instrText> PAGE </w:instrText></w:r>
<w:r><w:fldChar w:fldCharType="separate"/></w:r>
<w:r>O<w:t>A</w:t></w:r>
<w:sdt><w:sdtPr><w:tag w:val="result-control"/></w:sdtPr><w:sdtContent>
<w:r>O<w:t>one two</w:t></w:r>
</w:sdtContent></w:sdt>
<w:r><w:fldChar w:fldCharType="end"/></w:r>
```

SM, shared boundaries with two ordinary physical result owners, uses SB's prefix/begin and SE's end/suffix, with the same instruction and separate runs. Its exact result interval is `<w:r>O<w:t>A</w:t></w:r><w:r>O<w:t>B</w:t></w:r>`. Edited changes both O roots to E. Thus SB/SE exercise actual shared shell splitting, MX exercises mixed plain/control cached ownership, and SM exercises sharing plus multiple direct result sources. They do not authorize replacing any other required shared/nested Field obligation.

The original lower outer shared-span map is literal. SB has modeled coverage 2 and `[Some(prefix L), None(Field)]`. SE has coverage 2 and `[None(Field), Some(suffix R)]`. SM has coverage 3 and `[Some(prefix L), None(Field), Some(suffix R)]`. MX is one pure-marker bare Field with no optional shared-span bridge: field_source_run_fragments_at(0) returns None, not coverage1 with `[None(Field)]`. Its stored ordered cached paragraph separately owns a plain run and inline control. field_span_runs deliberately skips shared shape construction for a single bare Field at current text.rs:17258, while field_span_at requires a real FieldRunSpan at :23700. A missing shared bridge does not mean a missing Field or cached owner. Some fragments are materialized actual physical source shells retaining their root attributes and qualified opaque text attributes. None is the virtual Field entry, never an invented whole-run property source. The shared maps follow field_span_parts/field_span_at and field_source_run_fragments_at, currently text.rs:16889/:23694/:23561. The bare-MX distinction is separately required. The existing two-field lower regression at :37786-37835 independently specifies the analogous five-entry `[Some, None, Some, None, Some]` coverage and source properties. It is source evidence, not execution credit for these new fixtures.

The cached result preparation at comparison.rs:21733 takes the actual ordered owner projection when available, otherwise only the proved current contiguous physical-run owner. tracked_field_result at :21785/:21816 builds fresh local source owners from the real outer occurrence. Its synthetic paragraph covers only the actual cached result. Boundary L/R are outside and receive zero new property revisions. No nested Field is present, so the stricter nested-result anchor at :22012/:22032 is not bypassed or falsely called an admitted shared nested anchor.

| Fixture | Exact cached-result physical owner map | Run/default revisions | Word revisions | Character revisions | Accept destination | Reject destination |
|---|---|---|---|---|---|---|
| SB | One actual result run A, one paired source range | 1 | 1 | 1 | A italic with original x:note, L unchanged | A bold with original x:note, L unchanged |
| SE | One actual result run A, one paired source range | 1 | 1 | 1 | A italic with original x:note, R unchanged | A bold with original x:note, R unchanged |
| MX | Plain actual result run A plus one actual inline-control result run one two, pure markers | 2 | 4 | 8 | A and each emitted control fragment italic, original x:note and control tag unchanged | A and each emitted control fragment bold, original x:note and control tag unchanged |
| SM | Two physical result runs A and B inside shared boundaries | 2 | 2 | 2 | A/B italic, original x:note, L/R unchanged | A/B bold, original x:note, L/R unchanged |

SB/SE keep A whole through the existing paragraph same-signature path. MX has one whole plain result run in all modes, plus the existing control 1/3/7 emitter, hence literal 2/4/8. Word control fragments are one, space, two. Character fragments are o, n, e, space, t, w, o. Expected selected revision kinds are exclusively run-property revisions at those owners. No outer prefix/suffix property change, text del/ins or Field instruction/form change is expected. Exact rPr ordering, scopes, original opaque payload and source cuts apply separately to every emitted owner. Inspect the actual owner paths/ranges and pending XML, then selected-id and all A/R destinations after pending save/reopen. Do not count a virtual Field or diagnostics as the owners.

Two negative source-proof controls are required. N194-shape starts from SB and changes only the captured outer prefix model content after parsing, before calling the lower bridge, so the actual retained split shape no longer equals its captured shape. field_source_run_fragments_at(0) must be None, as the analogous existing clear-content control at text.rs:37831-37835 states. No comparison success is inferred from this deliberately stale lower owner. N194-anchor invokes existing private actual_field_result_range on the literal SB/SE shared physical boundary source, under its declared Word scope, in a source-level test. This asserts the helper boundary only, not an unproved public nested-occurrence route. The exact existing errors are respectively `nested result anchor has a shared or partial begin run` and `nested result anchor has a shared or partial end run` at comparison.rs:22012/:22032. Those are negative anchor cases, not permission to reject the nonnested positive SB/SE. Existing two reads, source-role checks and Field budget effects remain required.

A combined shared-boundary plus inline-control result U is an explicit ordinary-owner input as well as a parser boundary. Its actual shared begin/end markers prevent the pure-marker ordered complex-owner admission, leaving zero virtual Fields, outer runs L/empty/empty/A/R and one outer inline control. Preserve that parser and ownership classification, original marker/instruction bytes, shared L/R and control envelope. It is not MX's ordered cached owner, but its real ordinary A and control run are inside the proposed non-Field formatting support. No special exclusion freezes the old comparison shortcut.

Historical U default and explicit Run actually return two formatting-retained diagnostics at run[3] and content-control[0]/content[0], with zero revisions. Those are immutable predecessor outcomes. The two proposed ordinary shortcuts intentionally change that qualified supported-only publication. Derive each future count from its actual ordinary physical owners, rather than from MX or by holding the old diagnostic constant:

| U mode, no ignore flags | Ordinary direct A owner | Ordinary control one two owners | Prospective total rPrChange | Supported-only initial diagnostics |
|---|---|---|---|---|
| Default | 1 whole actual run | 1 whole actual run through changed same-content control branch | 2 | zero |
| Explicit Run | 1 whole actual run | 1 whole actual run | 2 | zero |
| Word | 1 equal-content paragraph run | 3 current control fragments one, space, two | 4 | zero |
| Character | 1 equal-content paragraph run | 7 current control scalar fragments o/n/e/space/t/w/o | 8 | zero |

This is a concrete prospective source-derived2/2/4/8 assertion. Source: compare_complex_paragraph's no-virtual-Field shortcut at current comparison.rs:21144, the proposed actual-source run publication, same-content control branch at :25191 and existing control alignment/publisher at :25235/:25535. Neither L/R nor marker/instruction runs have a supported property delta. The direct A source contributes one owner, and ordinary control compact_word_text=false retains its existing1/3/7 partition. The two changed roots retain identical original opaque x:note attributes. No unsupported input delta earns a residual diagnostic. Existing actual Word4/Character8 results corroborate that ordinary path, but do not qualify future Run2 or either resolved lifecycle. Numeric agreement with MX2/4/8 is incidental and supplies no cached-Field evidence.

U Accept must have italic supported properties on A and each emitted control fragment, exact original x:note authority and unchanged prefix L, suffix R, PAGE instruction, fldChar markers, result-control tag, shell order and package graph. U Reject restores bold original property source on those same emitted leaves while keeping every outside byte/owner. Independent policy baselines use the original U template with those literal supported values and the source-derived generated namespace closures, including canonical local Word binding on newly inserted i where patch_property_source extracts that child. They are not constructed by copying the result. No text del/ins solely for formatting, virtual Field, flattening or extra comparison is introduced. Q195's pending/resolved save/reopen, real second compare with zero actual revisions and separate repeated-resolution0 apply to both U destinations. Historical zero-revision Run is not the prospective Accept baseline.

Ordinary ignore options remain ordinary for U: no virtual Field exists to force cached-result inner formatting policy. Changing the two shortcuts does not grant a new lexical-marker ownership rule. Every per-mode publication, exact untouched boundary byte and current source/span premise must be qualified on fixed source before these prospective expectations become successful evidence. If actual U source correlation contradicts this derivation, stop and return that specific current discriminator to Root rather than excluding U or preserving its obsolete shortcut output.

The precise fallback does not prove public refusal. cached_result_owner_projection at text.rs:6670 returns None when ordered_result is absent. cached_result_physical_runs at :7359 can still supply current typed/simple/parsed physical runs, so prepared_field_result_owner at comparison.rs:21733 does not fail merely because the ordered projection is None. For the combined literal input the actual lower projection declines complex grouping at the retained typed boundary. The actual characterization establishes that it does not dispatch as the virtual Field required by tracked_field_result. Preserve that parser boundary, while qualifying the intentionally changed ordinary-owner comparison above. No flattening, new parser admission or unchanged-publication promise is selected.

These XML maps and numeric counts remain source-derived future support expectations. Actual characterization and the same-call emitted census now discriminate the admitted owners and actual MX cached dispatch as recorded below. They are not support GREEN. Preserve every original input, parser ownership boundary and failed expectation. Qualification must still assert literal source maps, all counts and both resolved destinations rather than relabel a positive fixture unsupported.


### Field, textbox and source authority

comparison_input at :3451 prepares actual package input and reparses source. SourceSnapshots captures input_role, story, real owner paths, result ancestry, source/root scopes and raw/typed cuts at :10345/:11334/:11822. SourceMetadata::run_source at :12118 is an actual local owner lookup. Derived cloned units require explicit captured property_sources. Keep every current operation-local read, package relation check, source hash/range check and Field budget effect. F385's proposed two-read source/analysis contract is a concurrent approved design, not a completed provider or permission to skip a read.

compare_field_xml at :20726 and tracked_field_result at :21778 retain effective instruction/form admission, actual simple/complex source, original and edited result ancestry, and existing recursion. tracked_field_result intentionally forces inner ignore_formatting=false. Therefore top-level ignore_formatting does not promise that cached Field-result formatting is ignored. ignore_fields retains its separate existing left bias. Preserve these policies exactly, including held/input roles and errors. Do not call compared_run_xml on an invented virtual CT_R property owner to bypass the Field wrapper.

Paired textbox work retains actual host Raw/Typed selection, relationship graph, geometry and parsed source witnesses at :24025. Leaf capture at :24258 and restoration at :24272 remain owned by the existing paired projection. Keep record_projection_actions, validate_fragment_partition at :16470, typed scalar ranges, raw shell attribution, emitted_fragment_leaves at :13443, splice_leaf_publications and original leaf occurrence restoration. Never infer VML and DrawingML admission from each other or from equal visible text. No additional all-story parse, normalized replay or relaxed budget is authorized.

### F386 persisted state and resolution composition

Use the approved URI `urn:rdocx:comparison:run-property-provenance:1` and single state attribute without additions. Values are prior-absent, current-absent and current-self-closing. Missing or foreign/versioned attributes retain exact legacy opaque behavior. The producer's source-backed mutually exclusive modeled-delta conditions remain unchanged. Paired-empty Some(default), self-closing raw-present/model-None and raw absence remain distinct.

F387 must work with pending save/reopen before resolution. Selected Accept restores edited supported modeled properties with original retained opaque authority. Selected Reject restores actual original prior properties and presence. CurrentSelfClosing yields a real Empty event only when retained children do not contradict that shape. Conflicts refuse atomically under F386, rather than dropping original opaque payload or retained changes. Selected-only validation, direct-numbering and wrong-kind first-error ordering stay provider-owned. Unselected owned malformed markers do not become a new eager full-document refusal. Do not add author/id encoding, a runtime side cache, global None/empty equality or a second compatibility grammar.

### Q195 second comparison after resolved save/reopen

Repeated resolution is a separate idempotence control. B15 also requires a second actual comparison call. For each initial fixture, options and resolution destination D in Accept/Reject, first save the pending comparison, reopen it, resolve D, save the resolved result and reopen again as R_D. Independently construct a revision-free policy baseline B_D from the fixture's original source template and literal expected values. B_Reject has original supported values/presence. B_Accept has the admitted edited supported values/presence, with original unsupported root/opaque/QName authority, original ignored content/story/whitespace policy, original control envelopes and package/style/relationship policy. Cached Field-result formatting follows its forced inner policy. Do not use the resolved document, accept/reject on the same comparison, or its serializer output to manufacture B_D.

Compare R_D as original against independently constructed B_D as edited, using the same effective options, author and timestamp. Inspect literal per-owner direct values/presence, raw opaque attributes/children, physical owner boundaries where required and unchanged package parts before and after that second comparison. Byte identity is required for retained untouched source and package parts, not a fictional promise that every revised lexical root has edited spelling. Both B_D and R_D must have an empty actual all-story revision collection before the second comparison. The second comparison must create zero actual revisions and preserve the expected destination policy values. Check again after saving and reopening its output. Empty diagnostics alone never proves any of these assertions, and supported-only fixtures separately require no residual diagnostic. Mixed opaque/ignored fixtures use their explicit policy baseline rather than demanding unsupported edited bytes.

- Native: reopen R_D and B_D as Document values, call `r_d.compare_with_options(&b_d, author, timestamp, &options)`, then assert `r_d.story_revisions()?.len() == 0`. Save/reopen and enumerate story_revisions again, with literal owner/raw/package assertions. This is a real second compare, not a second resolver call.
- Installed Python: load independent R_D and B_D packages, invoke `r_d.compare(b_d, author, timestamp, granularity=..., ignore_formatting=..., ignore_whitespace=..., ignore_fields=..., ignore_comments=..., ignored_stories=...)` with the same actual keyword values. Assert the actual `r_d.revisions` tuple is empty before, immediately after and after output save/reopen. revision_snapshots at document.rs:17311-17333 obtains the all-story Native records. Diagnostic tuple is a distinct returned value.
- CLI: invoke `rdocx compare R_D.docx B_D.docx --author A --timestamp 2026-01-01T00:00:00Z --granularity <same> <same ignore switches> -o second-D.docx --json`. Assert JSON revisions=0, main_story_revisions=0 and stories=[] from the actual compare command at commands.rs:1995-2082. Invoke `rdocx revision list second-D.docx --json` and assert actual revisions=[] after its package open. Native/Python independently inspect the CLI package's owner/raw/policy values. CLI list output cannot be replaced by diagnostic count or compare metadata alone.

Separately, repeat the same resolution operation on each resolved reopened result and assert its returned resolved count is zero and actual revisions remain empty. These two operations have separate receipts and assertions. Apply the second-comparison lifecycle to A1/A2/A4/A5/A6/A7/A10/A11 representative Native cases and installed Python/CLI cross-consumer cases, including both destinations, the control 1/3/7 and mixed Field 2/4/8 partitions, absent/self-closing/paired-empty shapes, original opaque payload and ignored content. The option-specific baseline is independently explicit for each selected case.

## Consumer map

| Rule | Entry points and output | Provider and caller policy | Lifecycle |
|---|---|---|---|
| Ordinary/protected paragraphs | Document::compare and compare_with_options, compare_paragraph, complex/granular dispatch | F386 source compositor, actual per-run sources and original parent | compare, pending save/reopen, selected and all Accept/Reject, save/reopen |
| Inline controls | compare_control/from_xml/content and compare_control_runs_with_options | Control envelope/metadata checks first, existing raw cuts and granular owners | Same lifecycle plus nested controls/tables |
| Fields | compare_field_xml and tracked_field_result | Real cached result ancestry, inner ignore_formatting=false, ignore_fields separate | Simple/complex and nested result, pending and resolved reopen |
| VML/DrawingML textbox | project_paired_textboxes and real result recursion | Separate host/source/graph proof, actual leaf mapping | Compare, publication, selected resolution, both reopen destinations |
| Native resolution | story_revisions, accept/reject selected/all, revision.rs provider | Genuine actual revisions and provider selected-only semantics | Inspect pending, resolve, save/reopen, second compare against independent policy baseline, inspect actual zero revisions, separately repeat resolution |
| Python | Existing Python Document.compare keyword options at :15256 and revision wrappers at :17336-17386 in crates/rdocx-py/src/document.rs | Same native provider, no new stub/API | Native-produced package, installed Python load/compare/resolve/save, Native reread |
| CLI | Existing compare and revision inspection/resolution commands in crates/rdocx-cli/src/commands.rs | Existing parser defaults and options, no new switch | Native-produced inputs, actual command output package, Python/Native read |

No rendering code or public getter changes. Actual Word and schema checks qualify generated revisions and empty-state retention independently of Native model round trips. Python and CLI may not substitute diagnostic emptiness for actual revision emptiness.

## Behavior contracts and evidence

| Placement | Exact behavior | Primary source | Planned discriminator |
|---|---|---|---|
| Matched protected run | Supported direct delta becomes rPrChange, no text del/ins solely for formatting | comparison.rs:18065/:20009 and approved F386 | A1 and A2 |
| Ordinary granular control | Keep actual emitted cardinality and each fragment's source | :20180/:20347/:16999/:17929 | A2 literal 1/3/7 |
| Direct and inherited properties | No new effective-style materialization, original opaque root preserved | F386 Q183, source snapshots :11334 | A5 both-present opaque-left/opaque-right |
| Field result | Existing forced inner formatting policy and both checked source roles remain | :20726/:21778 | A3/A6 opposite top-level ignore modes |
| Empty shapes | Three states only, paired empty distinct, both A/R after pending reopen | Approved F386 grammar and resolver | A4 |
| Context and atomicity | Real source/parent/ranges, old errors precede newly fallible publication, no input commit on failure | :19481/:19503/:16470/:13443 | A9 |
| Actual revisions | Counts read from actual all-story revision collection before and after repeated resolution | Public revision inspection and donor limitation | A1/A10/A11 |

## Dependency readiness

Root registered the genuine LOCAL F387 -> F386 provider edge after independent full product contract pass2 f35c92c8. The plan header and HLD now name F-X386. The actual Q194 capture and independent pass5 close the identified design mechanism gap, without new-support execution credit. Before claim or implementation, F386 must have actual scoped validation, current meaningful RED/GREEN, zero-finding independent microscope, completed LOCAL handoff and integration as an ancestor of the F387 tree. Plan approval alone is insufficient. Root records formal F386 LOCAL complete at ec9856f2, with actual F402 oracle correction independently reviewed and integrated. The final Word, schema, installed, hash, resource, SemVer and sprint acceptance riders remain pending. F387 must verify this completed integrated ancestor at its eventual claimed Base and exact provider signatures and source/selection/compositor behavior before changing the two shortcuts and the bounded outer census partition. A changed provider contract returns to design review.

F385 overlap does not create a fictitious completed provider. Preserve its current source/model read behavior and coordinate shared comparison.rs ownership through separate claimed worktrees. Word16.115 marker-retention remains a final acceptance debt even after LOCAL provider readiness.

## Acceptance criteria

| ID | Input/setup | Observation or refusal | Consumers | Local discriminator | Final debt |
|---|---|---|---|---|---|
| A1 | Direct bold A to italic A inside hyperlink, bookmark and inline control | Actual rPrChange, no formatting-only text del/ins, supported-only diagnostic absent, Accept edited and Reject original semantics | Native, installed Python, CLI | protected_formatting_supported_owners | Full integrated verification |
| A2 | `one two` and two physical owners with raw cuts | Literal 1/1/1 paragraph and 1/3/7 control counts, two-owner 2/2/2, exact per-fragment source/pPr/opaque/ns | All granularities | protected_formatting_emitted_owner_counts | Same-input cross-consumer results |
| A3 | Default/explicit Run, Word, Character, individual and combined ignore flags | Existing ordinary ignore and granular actions retained, Field-result forced formatting policy retained, ignored units not invented revisions | Every caller | protected_formatting_option_policy | Installed option coverage |
| A4 | Absent, self-closing, paired-empty, nonempty and original opaque conflicts | F386 three-state pending XML, save/reopen then both destinations, model/raw shape distinct, repeat revision collection zero, selected/unselected behavior | Producer and resolver | protected_formatting_property_state_lifecycle | Word retention all three states, loss fails |
| A5 | Direct supported delta plus differing original/edited opaque root and QName attr, inherited-only style change | Edited supported slots with original opaque authority, original exact prior after Reject, residual diagnostics only when earned, no inherited-only materialization | All protected owners | protected_formatting_opaque_and_inherited | Schema and namespace qualification |
| A6 | Simple, complex, nested, SB/SE/SM shared boundaries and MX mixed cached-result owners | SB/SE 1/1/1, SM 2/2/2 and MX 2/4/8 actual emitted counts with literal source maps and both destination baselines, same instruction/form policy, both input reads/budgets retained, old refusal controls | Native/Python/CLI | protected_formatting_field_result_owners | Native corpus including shared Begin/End |
| A7 | VML and DrawingML textbox hosts, nontrivial result cuts | Independent source/graph qualification, exact typed/raw leaves and original host preservation, both destinations agree | Projection and resolver | protected_formatting_textbox_sources | Word native-produced inputs |
| A8 | Main body, header/footer, footnote/endnote and nested table/control story placements admitted by existing API | Only existing reachable qualified story owners change, actual all-story counts and original source order retained | Story graph | protected_formatting_related_stories | Final Native/Python all-story suites |
| A9 | Wrong source role, stale scope, crossed raw cut, unsupported structure, old control-property error plus new property conflict | Exact old error priority and atomic unchanged held documents, no fabricated source or broad fallback success | All callers | protected_formatting_atomic_source_refusals | Integrated resource proof |
| A10 | Same Native-produced package through installed Python and CLI | Actual pending counts, both resolved semantic/raw destinations and reopen agreement, stale held handles keep existing behavior, no new API/stub | Bindings and CLI | protected_formatting_cross_consumer | Installed wheel, CLI and SemVer union |
| A11 | Unchanged/no-op, text-plus-format, ordinary controls including U, and held revision donor | Existing ordinary counts and routing retained outside the intentional shortcut support expansion. U ordinary supported-only totals2/2/4/8 and both destinations as derived above. Zero actual revisions on genuine no-op and second compare against each independent destination policy baseline, separate repeat-resolution count zero, held revision refusal unchanged despite ignore flags | All consumers | protected_formatting_ordinary_controls | Existing corpus/hash harness |
| A12 | All new serialized property placements and resource workloads | Valid rPr/rPrChange child order, exact retained opaque source, no extra broad reads/Field effects, separate Word evidence, 49 baselines not rerecorded | Full product | Local schema/source-work checks | Full verify, Word16.115, resources, SemVer |

C10 maps A2/A3/A9/A11. C16 maps A1/A5/A8. B15 maps A1/A4/A10/A11 and requires actual revision counts independent of diagnostics. B16 maps A2/A3/A6/A10. Existing donor held-owner regression remains a refusal control, not credit for new support.

## Test matrix

| Case | Combined axes | Literal observation | Wrong implementation rejected |
|---|---|---|---|
| M1 | Hyperlink and bookmark same text, all modes | 1 each, independent Accept italic/Reject bold | Broad text replacement or original-retaining shortcut |
| M2 | Inline control `one two`, all modes and opaque attr | 1/3/7, source-qualified current/prior per fragment | Universal coalescing or clone-address source loss |
| M3 | Two physical control runs, shell gap/raw element | 2/2/2 and byte-preserved gap | Equal-text/ordinal ownership merge |
| M4 | Modeled delta with original opaque-left and edited opaque-right | Current modeled-right plus opaque-left, prior exact original | Whole edited raw root authority |
| M5 | Three owned states plus paired-empty, pending reopen before A/R | Exact state/raw/model matrix, second compare against independent Accept/Reject baselines creates zero revisions, separate repeat resolution | None/empty collapse or reopen-only cache |
| M6 | Field simple/complex/nested with top-level ignore_formatting true | Existing inner formatting still tracked where qualified | Flattening virtual Field or propagating wrong ignore flag |
| M7 | Separate VML/DrawingML raw and typed leaves | Selected scalar ranges and host namespaces preserved | Borrowed textbox proof or dropped raw cuts |
| M8 | Ignored whitespace/tab/break beside changed content, Run/Word/Character | Existing Preserve/Drop actions and actual remaining owner counts | Fixed aggregate counts overriding action policy |
| M9 | Old control mismatch plus malformed new owned property source | Old mismatch first and unchanged inputs | New eager publication changing error priority |
| M10 | Existing ordinary text edits, supported-only and unsupported-only formatting | Existing text routing/counts, old unsupported behavior | Unsolicited support expansion or diagnostics treated as revisions |
| M11 | Native -> Python -> Native and Native -> CLI -> Python | Independent both destination semantics, save/reopen then second actual compare, all-story counts zero, separate repeat resolution | Same-consumer correlated serializer/parser mistake |
| M12 | Selected/unselected malformed, foreign/version marker and direct-numbering legacy | Provider selected-only and first-error contracts exactly retained | Global marker validation or forged absence |
| M14 | Actual Field-owned direct sdt plus ordinary outer controls, ignored Fields fast path, nonempty surrounding leaves | Single linear emitted-interval partition, exact outside cardinality/first errors and rebased leaves,3/3/5/9 combined counts | Drop-all-sdt, text/ptr authority, stale source offsets, duplicate inner compare or empty-leaf proof |
| M13 | U shared lexical boundaries, zero virtual Fields, ordinary A plus one two control, all four modes | Prospective2/2/4/8 rPrChange, no supported-only initial residual diagnostic, literal both destinations and unchanged L/R/markers/control | Freezing obsolete Run diagnostics, excluding U or borrowing U as MX cached-owner proof |

The matrix is risk-based rather than a Cartesian product. Cover each new shortcut directly and each existing granular publisher with the literal owner discriminator. Native exercises all detailed source-cut combinations. Installed Python/CLI exercise representative ordinary, control, Field and textbox placements plus every public granularity and A/R operation. Their shared native engine does not justify omitting serialization, exception or option-projection checks. No inherited-font rendering expansion or unrelated PresentationML behavior is promised.

## Rejected alternatives

- One revision per input/virtual run in every mode would change existing Word/Character control counts and erase owner cuts.
- Routing every equal-text pair through a whole-run fast path would bypass attribution and existing ordinary behavior.
- Using the edited whole raw rPr would violate original opaque authority and Q183.
- Treating zero diagnostics as zero revisions repeats the donor helper limitation.
- Materializing effective/inherited properties introduces a style resolver outside this support expansion.
- Duplicating F386 provenance or using runtime state would lose pending save/reopen meaning and create a second grammar.
- Skipping the Field second read or returning normalized analysis operands would violate current source authority and F385 composition.

## Test plan

The feature gate is regression. The Field-interval additions use existing comparison.rs::tests and existing integration entrypoints only, with the exact discriminator cases below. No new test file/module/helper is authorized. Add modules to the existing integration regression entrypoint rather than another tests binary. Names above are planned, not executed evidence. Reduce and pin each current failure against an actual identified applicable old source before implementing. Obtain actual GREEN, source sweeps and discriminating mutants on the fixed identified source. A mismatch in inherited or opaque expectations must be resolved from actual source rather than redefined as a passing test.

| Timing | Category | Test | Asserts |
|---|---|---|---|
| Local before source change | regression | A1/A2 actual old-source cases | Current qualified Run shortcut failure, existing Word/Character count characterization and genuine diagnostic/revision separation |
| Local fixed source | regression | A1-A12 named groups plus M14 | Both destination semantics independently, pending and resolved save/reopen, second compare against each independent policy baseline, all actual revision counts |
| Local fixed source | source and mutant | Restore each old shortcut, force one everywhere, use clone address, omit edited property source, overwrite original opaque, drop raw cut, ignore Field inner policy, skip checked read | Each relevant discriminator fails for its own cause, restored candidate passes |
| Local scoped completion | workflow | /verify --scoped F-X387 | Required scoped gate, prose, adapter and handoff checks under canonical workflow |
| Final integrated source | validation | /verify --full and sprint-wide hash/schema/installed suites | Integrated result and exact build identity, no repeated whole suite per worker |
| Final integrated source | oracle | Word16.115 native-produced protected-owner cases and F386 marker retention | Pending-redline open/save retains all three states, A/R destinations and reopen semantics, exact Word version/source provenance |
| Final integrated source | resources | Existing final F286 NativeAll/PythonAll and RSS/timing plus affected source-work counters | Quiet identified final build, required budgets/reads/allocations unchanged, no fabricated result |
| Final integrated source | release behavior | Three-host SemVer union then F321 | Intentional formatting support/output change disclosed, no tag or publication here |

Retain actual raw XML and semantic expectations separately. Schema validation cannot prove Word retention, and Word UI success cannot prove exact opaque preservation. Do not re-record the 49 hash baselines. Final hosted CI push and dispatch remain INT's sole expressly allowed final-gate action.

## HLD impact

- docs/hld/03-architecture.md: actual emitted source-owner cardinality and original opaque authority for protected formatting.
- docs/hld/04-opc-and-packaging.md: qualified protected-run property publication, exact parent/source cuts and persisted F386 composition.
- docs/hld/10-bindings-spec.md: expanded supported placements, unchanged outside-domain diagnostic policy, granularity and Field ignore exception.
- docs/hld/12-testing-strategy.md: literal emitted-owner and cross-consumer pending/resolved evidence.
- docs/hld/14-development-backlog.md: implemented support boundary and Root-registered genuine provider edge when adopted.

## Risk routing

- Parser/serializer and XML creation/relocation: preserve rPr sequence and one rPrChange per emitted qualified run. Validate each real parent and byte-preserved opaque subtree. HLD04 source/namespace rules apply. No new lower parser grammar is introduced by F387.
- Shared semantic behavior, compatibility and empty collections: A1-A11 require same-input Native/Python/CLI both destinations, legacy/selected/foreign state and zero actual revision controls. Pin primary implementations and distinguish planned expectations from observations.
- Cached read facts/projections: actual cloned granular sources, Field ancestry and textbox leaf mappings retain actual owner/context, both reads and unchanged budget effects. A2/A6/A7/A9 exercise each.
- Public published-crate behavior and PyO3 consumer: no signature addition, but behavioral SemVer union and final package/dry-run/size checks remain due under the sprint rider. Final installed bindings and required WASM check run once over integrated source.
- External oracle and contributed PR: keep PR/head/body pins and all C10/C16/B15/B16 acceptance rows. Pin actual Word16.115 and native-produced source. No unsupported SDK/Python oracle claim substitutes for Word marker retention.
- Performance and bounded edits: preserve current source-read/Field effects and final identified-build resource ratios. No extra all-story analysis or relaxed budget.
- Completion/evidence: Root alone registers dependencies/status and reruns metadata policy suite after actual status changes. This preparation does not alter status.

## Hash harness

Expected existing 49 baselines unchanged. The feature intentionally changes newly qualified formatting-only comparison output, declared in this plan and the implementation's labeled behavioral commit. Preserve current ordinary output. Any actual unexplained existing harness delta blocks completion and returns to INT. Never re-record baselines to hide a delta.

## Implementation checklist

- [x] Independent full product contract pass2 reached zero defects, smells and nitpicks. Root registered the genuine F386 LOCAL edge.
- [x] Root adopted the revised Q194 emitted-interval contract after independent pass5 reached zero defects, smells and nitpicks. Actual capture remains diagnostic evidence, not support qualification.
- [ ] F386 completed and integrated provider proven before claim, exact source and signature rechecked.
- [ ] Current RED and old ordinary/granular characterization frozen with actual receipts.
- [ ] Two non-Field shortcut changes and the Field-owned outer census partition implemented with single-pass child checks, original authority and transactional leaf publication.
- [ ] Actual per-mode owner cardinalities and both destinations verified, including pending reopen and source shape.
- [ ] Mutants and scoped gates passed with source identity, independent microscope repeated to zero defects, smells and nitpicks.
- [ ] HLD impact implemented and progress checkpoint/handoff prepared under workflow.
- [ ] Final integrated Word/schema/installed/resource/SemVer/CI debts remain explicit until actual INT acceptance.

## Open questions

Q-S961-INT-194 and Q-S961-INT-195 are registered and adopted by Root. The selected contracts above address their source-shaped fixture and subsequent-comparison requirements. No user decision is requested. Root registered the F386 dependency after independent pass2. F386 formal LOCAL is now recorded complete at ec9856f2, while exact integrated ancestry must be rechecked before claim. Actual ordinary characterization and its honest frontiers are recorded below. New F387 support execution and all final oracle evidence remain pending. Root adopted revision3 after independent contract pass5, SHA79dc923b14469d10f0336fcce046a9d68a62417406f0a3e0e806a9dc84bb912f, reached zero defects, smells and nitpicks. This approves the design only, not implementation or new-support acceptance.

### Actual bounded characterization and honest qualification limits

The ordinary characterization2 packet is `.claude/scratch/F-X387-characterization2-20261128`. Corrected test-only carrier1afc133be7810f0695810f6a8818573b0b23d18e3d2b4b1a16a5fe1d224eb3dc, actual copied allfeatures lib artifact262fc96d0174f733d1f2e317fc95dfe7b0369be67601e17ba4672e14d6f2d228, build/catalogue0 and F387 body101 are retained. Original authored build101 remains separate with no product credit. Actual23 top-level records contain20 public calls and3 N194 negatives, plus20 structural views. Source product comparisonc2c35641 and lower text558c79bb match current integrated bytes at metadata Base8cdfa7cbc25ceabc59c3c4b7e62ea21598b545c4. No new runtime was performed for this revision.

| Case | Actual structural observation | Actual public default/Run/Word/Character | Remaining boundary |
|---|---|---|---|
| SB | All4 original/edited input/prepared views have SN coverage2, one plain result A and no ordered_result | All4 acceptance-postcondition Err | New support and both resolved destinations unqualified |
| SE | All4 views have NS coverage2, one plain result A and no ordered_result | All4 acceptance-postcondition Err | Same, retain suffix and actual shared source |
| SM | All4 views have SNS coverage3, two plain results A/B and no ordered_result | All4 acceptance-postcondition Err | Same, preserve two actual owners and outside L/R |
| MX | All4 explicit structural views stop at authored expected-N assertion with actual optional bridge None | Default/Run acceptance-postcondition Err, Word/Character granular-control-correlation Err at body/paragraph[0] | Later explicit prepared cached/source-range checks unvisited. Actual stored owner facts additionally available in existing raw records below |
| U-combined | All4 views retain outer control and zero virtual Fields, no bridge | Historical Default/Run Ok with2diagnostics/0revisions, Word/Character Ok with4/8 RunPropertyChange after pending reopen | Separate prospective ordinary2/2/4/8 publication and both destinations above must qualify. Never MX cached-Field qualification |
| N194 | Stale outside model observes None, private SB/SE anchor calls retain exact begin/end errors | All3 negative controls complete | No public-route refusal is inferred |

The MX structural failure is a characterization expectation mismatch, not a lower refusal. Preserve every original failed source/log/assertion. Existing raw POLICY3 records already supply the missing basic stored-owner facts before that assertion: F387-body.stderr:6987/:6989 and :7011/:7013 contain exact original/edited MX outer source and full model, ordered_result Some, plain A plus the actual result-control one two, and no outer modeled content_controls. Lines6988/:7012 explicitly record bridge Ok(None), actual Field owner IDs1065/1066, actual source fragments and complete Field Debug. The read-only supplement Q194-MX-EXISTING-RAW-EXTRACT.json binds those actual lines to the original raw hash. It does not convert the unvisited later explicit cached projection/range assertions into passing observations.

Field::eq at current text.rs:8910 compares ordered paragraphs and cached_result_runs. It does not universally omit cached formatting. The recorded original ordered paragraph contains bold and edited contains italic, so source evaluation predicts unequal same_owner values. No actual Field::eq return was logged and no early-noop repair is selected. For mixed ordered controls, cached_result_runs/physical flat-run fallback can be None because contiguous_ordered_result_runs at :12503 requires direct Run paths only. That is distinct from stored_ordered_result Some and the existing cached_result_owner_projection callable. Never flatten its control or fabricate a Field source to bypass this distinction.

The genuine current cached-owner chain is: complete pure marker/result geometry and typed-boundary admission at text.rs:14463/:16226, transfer_complete_complex_result at :16239, publication of complete actual runs and control into the ordered paragraph at :14860/:14901/:15038, cached_result_owner_projection at :6919, then prepared_field_result_owner at comparison.rs:27047. The latter chooses that owned projection before the proved physical-run fallback. SourceSnapshots::paragraph captures the actual outer Field occurrence and scope at :12242. tracked_field_result at :27092 consumes actual original/edited occurrences, constructs scoped result paragraphs, captures current owner paths and forces inner ignore_formatting=false. These existing callables are the intended source-qualified route, not an invented Source constructor or public role7 annotation. SB/SE/SM use their proved flat physical result runs when no ordered owner exists, retaining their separate shared source shell.

### Actual same-call MX capture and callable closure

Root adopted the ended two-site diagnostic capture, execution manifest Q194-CENSUS-EXECUTION-MANIFEST.json SHA28d3b4d8098e736ff4f6dfcaac0329c7f3d08b62baca500cabdfbe099391f21e. The unchanged original Q194 test still fails its four authored bridge-N assertions, actual None. Build/catalogue0 and expected body101 are not new-support RED or GREEN. Actual23 records,20 public calls and20 structural views retain all prior frontiers and U historical behavior.

| Actual MX public call | Real Field append range | Physical direct sdt range | Actual outer modeled controls |
|---|---|---|---|
| Word, stderr7860/7861 | [111,2412) | [766,2369) | original0, edited0 |
| Character, stderr8053/8054 | [111,4340) | [766,4297) | original0, edited0 |

Q194-CENSUS-MX-CONTAINMENT.json SHAdfc6dc7863bde9a31a8ff3152d9d3c4e391e75c098534b33b4f889fa11c2f255 binds both same-call positives. Each append comes from actual aligned borrowed Field owners and real captured occurrence records, roles0/1, story body, owner path[(0,0)], slot0, bounds[5,409). The append cursor and exact candidate buffer slice establish the emitted interval. Exact fixture source bytes supplement identity but do not establish ownership. A process-wide pointer or text search is never authority. Actual relative, shifted and census leaf vectors are empty, and part_hash/part_span are None. No positive nonempty-leaf, package-hash or Field::eq-return observation is claimed.

The callable route is concrete. compare_granular_paragraph supplies the actual original/edited source selection to eight-operand compared_run_xml, whose Field dispatch at comparison.rs:25865 precedes physical property publication. compare_field_xml at :26040 checks actual form/instruction/source policy, complex_field_result at :27382 extracts the complex result, then tracked_field_result at :27092 calls prepared_field_result_owner at :27047. MX has the stored ordered owner, so cached_result_owner_projection at text.rs:6919 supplies its plain A and actual inline control. The fallback cached_result_physical_runs is not the MX premise. field_result_source_paragraph at :27067 supplies actual scope, not a fabricated source. Actual occurrences are checked for roles0/1 and equal story, current scoped result paragraphs are captured, and inner ignore_formatting is false at :27169. The actual inner result comparison returns before its generated Field replacement reaches interleave_granular_paragraph's recorded append. The observed appended result control has generated property revisions. These same-call observations establish successful ordinary MX cached-owner/result dispatch and publication, rather than relying solely on an unexecuted structural getter assertion.

actual_field_result_range is reached inside tracked_field_result only when cached_fields_in_source_order is nonempty. Original MX has plain A and one control, with no nested Field. Its actual complex result extraction is complex_field_result, which must succeed for the captured append. The separate strict nested-Field ancestry mechanism and its existing source-budget checks remain unchanged. N194's actual shared SB/SE begin/end errors remain required. Later explicit structural cached/range assertions in the original failed characterization remain unvisited, and no returned FieldEq boolean is retrospectively invented. There is no remaining missing callable for the original non-nested MX publication route. Nested and nonempty-leaf support still need their already-required affected qualification, rather than another blind characterization campaign.

### Smallest Field-owned emitted-interval partition

Q1310 is a material extension of the previously approved two-caller mechanism. It covers the regular paragraph publisher as well as both granular publishers. The two non-Field shortcut repairs remain unchanged. No parser change, Source fabrication, Field equality repair, public API, module, trait, generic or feature flag is authorized. Preserve the actual eight-operand compared_run_xml, tracked_field_result and Field/source capture contracts. The only new construct is the concrete private EmittedFieldInterval record below, used by three actual producers. Rename the existing compare_granular_controls policy owner to compare_paragraph_controls and centralize its existing duplicated owner qualification there. Do not add another policy helper or three independent partition implementations.

#### Complete publisher inventory and dispatch

Citations in this subsection refer to frozen worker comparison.rs SHA85547b1cdb4828226ba97ef504d6cbc4b13af7558feb75a5258c17021801b980, not historical plan offsets.

| Actual publisher | Candidate and owner facts | Shared enforcement and existing error kind |
|---|---|---|
| compare_granular_paragraph whole-run branch, :18449-18562 | Existing replace_paragraph_properties_and_runs result, actual original replacement index and paired edited index | compare_paragraph_controls, granular content controls |
| interleave_granular_paragraph, :20568-20725 | Actual aligned attributed owner indices, segment replacement index, output cursor and whole-owner append fact | compare_paragraph_controls, granular content controls |
| compare_complex_paragraph regular branch, :21454-21615 | Actual aligned original/edited run indices, exact existing run producer branch and candidate append cursor after retained source gaps | compare_paragraph_controls, paragraph content controls |

Default and explicit Run without ignore options make uses_attributed_run_path false at :18326. A paragraph with an ordinary outer control enters compare_complex_paragraph at :18134. A true Field excludes its non-Field shortcut at :21319. The regular branch calls compared_run_xml at :21514, whose Field dispatch at :26174 can emit a complete Field containing an already compared direct SDT. The old :21590 census and :21615 replace_direct_word_elements therefore need the same partition and selected-range replacement as the granular publishers. Neither bypassing the count nor changing dispatch repairs the replacement target set.

Word and Character use attributed publication. Existing ignore modes can also select that route. The whole-run fast path uses SourceMetadata::paragraph_contains_fields, whose ignore_fields policy can admit a real typed Field. Preserve that fast path, actual same-index paired owners and unchanged-control early return. Do not force granularity, clear ignore flags or flatten Field results to select another publisher. ignore_fields retains original Field policy with only the ordinary outer delta. ignore_formatting alone retains the forced inner Field formatting policy while ignoring the ordinary outer delta. Both flags retain the existing no-op/diagnostic routes, including any earlier return. Default and Run MX-plus-Z must publish3 property owners, Word5 and Character9, when neither flag is set.

The equal-content non-Field complex shortcut stages child comparisons once before run publication and already uses its combined run/control splice. It must not enter the shared census afterward or compare its children twice. compare_paragraph's basic run-only publisher has no modeled outer controls and no outer-SDT census. It retains its existing producer policy. Actual cached-result recursion through tracked_field_result calls compare_paragraph with genuine prepared owners and may reach any applicable publisher above, so it receives the same policy without a fabricated Source. compare_control_content and its run/interleave paths retain their actual enclosing sdtContent grammar and do not run a second paragraph-level outer census.

Other direct-SDT predicates are not omitted peers: compare_table at :23357/:23383, marked_table at :23482/:23498 and compare_row at :23744/:23776 operate at table or row child depth. A Field-result SDT is nested under an actual paragraph/cell there, not a direct table/row child. compare_cell_aligned/from_xml at :24118/:24493 select paragraph/table/control children of a cell, with Field controls nested in paragraphs. Marked/inserted/deleted paragraph publishers retain their whole-shell policies and do not replace direct outer controls after a Field comparison. Their existing errors and recursive calls stay unchanged. Future inventory changes require another source-based contract reconciliation, rather than treating this exclusion as permission to skip another actual publisher.

#### Concrete private representation and signatures

```rust
struct EmittedFieldInterval {
    emitted: Range<usize>,
    original: Option<usize>,
    edited: Option<usize>,
    whole: bool,
}

fn replace_paragraph_run_elements(
    paragraph: &CT_P, xml: &str, replacements: &[String],
) -> Result<(String, Vec<(usize, Range<usize>)>)>;

fn replace_paragraph_properties_and_runs(
    paragraph: &CT_P, original_source: Option<&str>,
    properties: &str, runs: &[String],
) -> Result<(String, Vec<(usize, Range<usize>)>)>;

fn compare_paragraph_controls(
    original: &CT_P, edited: &CT_P,
    publication: (&str, &[EmittedFieldInterval], &'static str),
    location: &str, metadata: &mut Metadata<'_>,
    diagnostics: &mut Vec<ComparisonDiagnostic>, leaf_mark: usize,
) -> Result<String>;
```

The third publication tuple operand is the caller's fixed existing error kind: granular content controls or paragraph content controls. It changes only the existing correlation message, not admission, partition or child policy. The existing Error::Other text remains `comparison could not correlate {kind} at {location}`. This avoids an eighth argument and avoids a configurable semantic mode. No public signature changes. The record lives beside the existing comparison implementation in the existing file, with no constructor, trait, forwarding wrapper or persistent cache.

The two optional indices refer only to borrowed original/edited paragraph runs in this call. whole describes the actual producer's complete owner append, not general model equality or a transferable source token. emitted is in the exact final candidate String supplied with the record, never a source range. No runtime Field id, text, control tag, relationship id, pointer alone, optional part_hash or empty PublicationLeaf establishes authority.

The whole-run replacement helpers retain modeled_paragraph_run_spans and existing errors. Compute final offsets in one forward pass over computed spans/replacement lengths, retained gaps and actual property-root length, then retain existing reverse replacement. Checked lengths and bounds precede mutation. Do not parse the candidate again, rescan per Field or use source offsets after replacement. Empty replacements and zero-width shared placeholders grant no interval. Return the unchanged successful String plus actual original owner indices and final Field slot ranges. Its caller maps the actual paired same-index owners into the concrete records. whole may describe a retained complete original Field under existing ignore policy as well as a complete comparison-produced Field, but not a partial source placeholder. The unchanged-control early return remains, with no new census or child calls.

The interleave caller keeps its existing arguments and Result<String>. For each actual Field candidate on either aligned side, record one nonempty interval using output.len() immediately before and after its existing append, after all preceding shell/source gaps. Derive original/edited from the actual attributed units. whole requires whole paired Field atoms, one unit per actual owner on both sides and the actual complete replacement rather than an unrelated exact_run slice. One-sided, partial or unproved candidates remain records with whole=false. Append once per actual replacement_index, not per cached physical run. Existing fragment leaf extension and shift_leaf_publications remain exactly once.

The regular caller keeps its current signature, boundary/property checks, actual original source, modeled run spans, run signatures, alignment and validate_field_alignment order. Do not add a Field getter or another alignment. Capture a parent leaf_mark before its run-publication loop. For each aligned branch retain the exact destination_parent and revision_parent computation, retained source gap, producer call, diagnostic order and output append. Record its start only after that gap and its end immediately after the actual append. Record a nonempty Field candidate when either real aligned run is a Field. A whole paired Field append through the existing compared_run_xml branch, including paired_run_replacement's actual two-Field dispatch at :30424, can claim whole=true, subject to the shared owner proof. A partial, one-sided or otherwise unproved Field append cannot. Existing ignored-original raw-copy continues, ignored-edited omission, deletion/insertion wrappers and paired_run_replacement branches retain their old work and first errors. Record their actual nonempty candidates without upgrading uncertain ownership. No zero-length candidate is fabricated.

Regular run leaf publications newly created by a producer are relative to that actual producer result. Use existing shift_leaf_publications on only that branch's new records with its actual paragraph append offset, exactly once, before the outer-control splice. compared_run_xml and paired_run_replacement own any internal fragment/wrapper offsets in the String they return. Do not add those offsets a second time. The regular one-sided deletion/insertion branches call publish_run_source at :21542/:21566, whose metadata argument is immutable at :26134, then IdAllocator::revision. Those calls create no new leaf records to shift and need no invented wrapper proof. Copying raw source likewise creates no invented leaf. tracked_field_result's separate metadata intentionally captures no Field leaves, which stays unchanged. Actual new paired textbox leaf records produced inside an existing producer still belong to its returned String and receive only this enclosing append shift. Preserve the final compare_paragraph restore_owner_root opening-length shift at :18276-18282 separately and once, after this local splice. No Field leaf is fabricated for an emitted interval.

After the regular tail append, call the shared policy once with its candidate, actual records, existing paragraph error kind and parent leaf_mark. Replace the old direct-SDT count/compare loop and replace_direct_word_elements, rather than retaining a second census. Do not recompute pPr or reorder run/child publication. Preserve the existing outer comparison transaction and truncate newly staged leaves to the parent mark on an error, without redoing fallible reads or comparisons. Package and caller-held documents remain uncommitted on failure.

#### One current-frame proof and one strict partition

The shared function first calls existing direct_word_element_spans once, preserving current XML parse/error priority. Validate interval order, disjointness, UTF-8 boundaries and bounds against that same candidate, without sorting away contradictory producer facts. Qualify records in this one consumer, removing the two duplicated producer proof blocks. Resolve the nearest active source frame containing both actual borrowed paragraph owner paths once. Never borrow an older frame's Field record to fill a missing current association. Compute actual Field ordinals once in each paragraph's physical modeled run/content order, consistent with SourceSnapshots::paragraph at :12223.

For whole paired candidates, find each actual borrowed Field through its actual run index and require that frame's real field_occurrences for it. Require input roles0/1, current matching story, owner_path equal to the actual paragraph's captured path and field_slot equal to that actual Field ordinal. Preserve actual source/scope/bounds, with no new lexical prefix, source-length, leaf-presence or optional part_hash equality. Ambiguous paragraphs, unproved_result_owners, missing/nonunique association or contradictory owner indices cannot qualify. whole=false remains unqualified. Do not construct Source, project/get cached results, materialize owners, replay comparison or read raw XML to obtain this proof.

Walk ordered intervals and ordered physical direct-SDT ranges using two forward indices. A direct SDT wholly inside exactly one qualified interval is already owned and compared or retained by that Field publisher. Keep its bytes and omit it from the outer vector. An SDT outside all intervals remains an ordinary outer control. Crossing, overlapping, ambiguous or unqualified intersecting intervals retain the existing caller-specific correlation Error::Other at the census boundary. An unqualified interval containing no direct SDT creates no new refusal. Missing interval evidence never authorizes silent exclusion or blanket Field-SDT removal.

Apply the existing strict ordinary outer cardinality check to the selected vector, preserving original/edited outer pairing, index locations, source_child namespace closure, first child errors and compare_control_from_xml order. Each genuine outer control is compared once. Field controls are not compared again. Missing/extra ordinary controls still fail before child property publication. Collect each child result and its actual child leaves. Pass exactly the selected outer ranges, replacements and child leaves to existing splice_leaf_publications and replace_ranges with sdt labels. Never use replace_direct_word_elements or a filtered count with all physical replacement targets. Retained Field bytes, raw gaps and surrounding physical run leaves are preserved and rebased once. Discard all interval records after the call.

The partition is O(F+S) with O(F+O) entries for F actual Field candidates, S physical direct controls and O selected ordinary controls. Frame qualification uses one reverse frame traversal, one ordinal pass per paragraph and expected constant-time occurrence/path lookups per candidate. Producer bookkeeping uses existing alignment/spans, with no F-by-S, repeated frame scan per Field, repeated source closure or whole-story copy per Field. Existing source-work, checked reads, Field effects and resource budgets remain required. New interval/ordinal/outer vectors are real work and allocations, not performance credit. No unrelated cache or broad source read is authorized.

### Required discriminators for this bounded addition

Keep A1 through A12, all original10 Q194 XML inputs, SB/SE1/1/1, SM2/2/2, MX2/4/8, U prospective2/2/4/8, Q195 independent destination baselines, two checked Field reads, ignore policies and existing selector baselines. The parser/model bridge for MX remains genuine optional None. Correcting that old authored structural assertion in a later approved implementation carrier must preserve every other predicate, raw input, existing N194 control and public call. Its historical four failures remain archived. No current support success is claimed.

1. Original MX Word/Character must now retain and qualify the actual Field-owned physical sdt without an outer count error. Default/Run also require the two non-Field repairs inside the real cached owner. Assert literal2/4/8 property revisions, exact original control envelope, opaque bytes, instruction, markers and both source-derived destinations through pending save/reopen and Q195. A typed Field interval cannot be replaced by text matching or an empty leaf vector.
2. Add an ordinary single-run outer control after the original MX Field end, text Z with the same direct bold-to-italic delta. Preserve the original MX content and its two input literals as separate original fixtures. The combined fixture has one modeled outer control and two physical direct controls before resolution. Default/Run/Word/Character totals are3/3/5/9, from Field2/2/4/8 plus one independent physical outer owner. Only the Field-owned control is excluded. Verify both controls and surrounding markers after both resolutions and the real second comparison. This rejects dropping all physical sdt spans or replacing them with a filtered-count-only waiver.
3. On that same partner, ignore_fields=true retains the original Field with zero new inner property revisions, while the changed ordinary Z control contributes one in each mode. It exercises the whole-run interval transport where applicable. ignore_formatting=true alone retains forced inner Field totals2/2/4/8 and ignores the outer Z delta. Both ignore flags retain both original policies with zero new supported property revisions. Existing diagnostics are asserted separately rather than globally suppressed.
4. Cover zero/one/many Field intervals and genuine outer controls on both sides, preserving lexical aliases and source/shadow authority. Existing nested Field ownership/budget cases remain required. Through actual producer outputs, assert ordered disjoint emitted intervals before private negative tests perturb only the facts to missing, false, crossing, duplicate or out-of-range. These private negatives earn no positive Source authority. Exact old correlation cause and unchanged caller documents are required, alongside a genuine outside-cardinality error plus malformed child-property input to preserve old first-error order.
5. Nonempty leaf propagation needs actual qualification, since capture vectors were empty. Use the existing paired textbox story publisher at comparison.rs:30668, which temporarily sets leaf_capture=true, with the MX-plus-outer-control paragraph inside its actual source-qualified host. Retain its existing graph/source admission. tracked_field_result deliberately constructs separate metadata with leaf_capture=false, and compared_run_xml returns its Field result before physical run leaf publication. Preserve and assert that Field-side absence. The genuine ordinary outer Z control and surrounding ordinary physical run publications supply the nonempty parent leaf records under the enclosing capture. Assert their actual source-qualified owners, exact typed/raw cuts, disjoint rebased output ranges and both destination host preservation. Inspect those ranges against the selected outer splice and untouched Field bytes. Never fabricate a Field leaf to claim coverage or silently accept an empty surrounding vector. A private existing leaf test may additionally isolate selected-range rebasing, but cannot replace the reachable public textbox control.

Meaningful faults restore each old non-Field shortcut separately, omit Field interval transport, omit only whole-run transport, omit only regular complex-paragraph transport, filter every sdt, use input offsets after emitted revisions, and splice using all physical controls. Each must fail its named literal owner/cardinality/raw/leaf discriminator for a semantic reason. A compile failure or unchanged-body101 from the old wrong MX bridge is not a kill. Restore exact source and qualify affected GREEN. No mutant is executed by this proposal.

Original Q194 acceptance and final Native/Python/CLI/Word/hash/schema/resource/SemVer riders remain complete in scope. Actual new support is unqualified. The earlier two-granular-caller contract was approved after independent pass5. Q1310 now requires independent material contract closure and Root adoption for the complete three-publisher amendment before any production continuation. The current85547 source remains frozen and uncompiled. No new support, completion or runtime outcome follows from this proposal.

The unchanged mixed Field-plus-Z test protected_formatting_field_and_outer_control_keep_separate_ignore_policies already invokes Word, Character, Default and Run, then both destinations and Q195 with independent Q1305 owner oracles under every ignore combination. After the two earlier modes succeed, actual Default/Run3 are mandatory discriminators for the regular producer. Omit only regular transport or replace using all physical SDTs must fail its actual owner/count/raw/leaf assertion or existing paragraph correlation cause. OLD runtime2 reached only Word, so Default/Run RED is source-supported, not executed. Retain the six actual admitted OLD failures, structural20/N1943 passes, seven catalogues and38 unvisited cells exactly. Source2 placement build warnings and all historical characterization failures remain separate. No44-cell GREEN or completed A/R/Q195 tail is claimed.

The existing HLD impact list and A1-A12 remain unchanged. Its paragraph source-span, resource and ownership intent must describe all three publishers once implemented. Required zero/one/many and invalid-interval controls, old first-error controls, genuine nonempty textbox leaf custody, sensitivities, full microscope and scoped gates still apply to all affected callers. The public textbox case must include Default/Run regular publication as well as granular publication, with actual surrounding run/outer-control leaves and intentional Field-side absence. A privately isolated range check cannot replace that reachable qualification.

## Q1310 amendment disposition

Root adopted the complete three-publisher amendment on 2026-11-29 after independent Q1310 contract pass1 reported zero defects, smells and nitpicks. The regular publisher, shared concrete interval record, caller-specific cause and source-qualified leaf requirements above are now approved contract. The frozen85547 implementation remains uncompiled and requires amendment before execution. All original A1-A12, actual RED limits, remaining LOCAL controls and final riders remain mandatory. Earlier proposal wording records its pre-adoption epoch, not a continuing approval hold.


## Q1318 and Q1319 complete guard and input-association amendment

This material amendment is proposed, not approved. Its authority is the sole canonical plan0e4c6282 and Root's adopted diagnostic causes, with no source application. Current frozen worker comparison.rsa2d72ff0a4208427d4cdea35c7e36bc976c7a2ee23c7cf79697e2b5a893854ac is the line-reference epoch in this section. It compiled successfully into actual ff0a26a8 and the first FIXED bodies have actual partial outcomes. The earlier uncompiled85547/Q1310 statements retain their historical attribution, not current execution status.

All original A1-A12, Q194/Q195, three Q1310 emitted publishers, literal revision counts, ten original inputs and unchanged seven tests remain. No input or oracle correction, relaxed opaque policy, new public API, Source constructor, crate/module/file, trait, generic, flag, allowance or role is selected. This amendment adds only substantive concrete private logic in existing comparison.rs and controls in its actual existing tests module. No broader Field parser/equality redesign is proposed.

### Actual causes and qualification limits

Existing policy diagnostic packet POLICY-DIAGNOSTIC1, under F-X387-FIXED-runtime1-20261129, has actual three direct101 bodies. SB.stderr:419 and MX.stderr:429 show equal content/property_markers/hosts/content_metadata but different GuardField fields. Their first differing member is the accepted modeled italic property's retained namespace-closed i carrier versus bare edited i. MX also compares physical display segments A/one/space/two against A/one two. Current GuardField::of:9502 copies complete CT_RPr and physical segment boundaries into derived equality. This is not failed italic publication. Do not make the property writer erase its required namespace declaration to satisfy this guard.

MXplusZ.stderr:199 has actual Field result-control with3 physical runs then outside-control Z with1. SourceSnapshots::paragraph:12317 zips its sole modeled outer control with the first physical result-control. self.control:12652 and modeled_control_source_spans:14354 then raise the actual source-control ownership error. This is an input/source-association consumer, distinct from Q1310's emitted candidate partition.

Prior actual first FIXED structural20/N1943 and bookmark4/inline4/U4 complete bodies retain their own epochs. SB/default, MX/word and MX-plus-Z/word have no completed first cell or dependent A/R/Q195 tail. Diagnostic101 is neither new support GREEN nor automatically an additional RED. Default/Run mixed Field+Z and all remaining modes remain unvisited. Preserve source/receipt/artifact joins and every actual first assertion when rerunning after a separately approved implementation.

### Complete affected consumer inventory

| Invariant consumer | Actual paths and application |
|---|---|
| Field semantic postcondition | GuardProjection::run:9880-9937 constructs GuardField::of, validates graph identities and records actual occurrences. of recursively builds instruction_fields and result_fields. The new qualification runs only after the old graph checks for that root, before its guard identity is consumed |
| Main/related/all-story guard | normalized_package:8826 -> guard_source_body_at:10035 for main, guard_story_part/guard_story_owners for normal related owners, with existing admission and source coordinates. All use the same GuardProjection path, with no copied Field equality |
| Nested textbox/Field guard | GuardProjection::host:9808 recursively guards actual admitted textbox bodies. SourceSnapshots::capture_result_descendants and graph_owner retain the existing genuine prepared/cached ownership and graph acquisition. Nested instruction/result Field guard nodes use the same qualification and equality, never cross-owner text concatenation |
| Existing conversion exception | validate_field_conversion_role/map_field_conversion_role at:8219/:8510 validate independently observed input/allocated result and only then change complex encoding state. New display facts cannot replace those proofs or create a new conversion exception. Keep metadata/source budgets and graph checks |
| Snapshot paragraph control ownership | SourceSnapshots::paragraph:12062, including properties_only/guard_graphs and recursive body/cell/control/revision/prepared-result callers, selects actual outer spans from input Field geometry and uses that same vector for all control records |
| Other snapshot owners | SourceSnapshots::table:12401 and row:12468 own direct table/row SDTs. A Field result SDT is nested below paragraph/cell, not at those depths. cell's cell_child_spans and control's modeled_control_source_spans already consume actual complete child/Field extents. Keep their own admission and first errors. No blanket replacement of all SDT scans |
| Emitted output owners | Q1310 compare_granular_paragraph whole-run, interleave_granular_paragraph and regular compare_complex_paragraph retain their one existing compare_paragraph_controls policy, typed append records, selected splice and leaf rules. New input evidence never masquerades as an EmittedFieldInterval |
| Non-Field no-op/source policy | Existing source-aware complex/control shortcut repairs and ordinary property diagnostics remain unchanged. NoField shortcut does not run the outer census twice. Table/row/marked publishers and opaque wrappers keep their actual grammar |

The existing ContentMetadata contract at comparison.rs:8935 explicitly distinguishes physical partitions as source witnesses from normalized equality keys. This permits equivalent fragmentation within one proven transparent content domain, never exchange of independent control/Field/opaque owners. Actual pending revision counts and per-owner source selection remain separately asserted and are not normalized away by this postcondition representation.

### Q1318 finite private representation and callables

Keep current GuardField.segments as the exact legacy Vec<(String, Option<CT_RPr>)>. Keep every instruction/form/cache/dirty/locked/legacy/graph/nested-field member. Add an optional qualified display and operation-local segment owner keys captured from the existing effective_display_field_segments call, which currently discards that returned owner. Do not call that getter again to recover ownership. Keys select an actual occurrence in this same snapshots object, never prove ownership by pointer alone and never participate in cross-document equality.

```rust
#[derive(Clone, Debug)]
enum GuardFieldDisplayAtom {
    Text {
        owner: Vec<(u8, usize)>,
        text: String,
        properties: Option<rdocx_oxml::properties::CT_RPr>,
        residual: Vec<String>,
    },
    Boundary {
        owner: Vec<(u8, usize)>,
        residual: Vec<String>,
    },
}

impl GuardField {
    fn qualify_display(
        &mut self, field: &rdocx_oxml::text::Field,
        sources: &SourceSnapshots,
    ) -> Result<()>;
}

fn field_guard_display_eq(
    left: &[GuardFieldDisplayAtom], right: &[GuardFieldDisplayAtom],
) -> bool;
```

GuardField gains display: Option<Vec<GuardFieldDisplayAtom>> and segment_owners: Vec<usize>. of retains its current signature and old semantic getter/recursion. During that one existing getter iteration, capture each third returned Field owner beside the unchanged legacy tuple. No Field leaf, Source or output is constructed. GuardProjection::run calls qualify_display only after existing graph_identity succeeds. Qualify the current root and its existing instruction/result nodes using actual source occurrences and those captured owner keys. Convert GuardField's derived PartialEq to a substantive manual comparison: all existing non-segment members compare unchanged. If BOTH displays are Some, call field_guard_display_eq. Otherwise compare the untouched legacy segment vectors. segment_owners is not an equality or persistence key. Missing proof never turns a known mismatch into equality.

qualify_display is the substantive source/semantic association owner, not a forwarding wrapper. It uses actual FieldSourceOccurrence source/scope/bounds and the actual current typed Field, validates the occurrence's owner/path/story/slot within the current SourceSnapshots and rejects ambiguous/unproved association for qualification. It introduces no requirement for nonempty PublicationLeaf or optional part_hash, since both can genuinely be absent. Unknown, unproved partial or unsupported display geometry leaves display None, preserving exact legacy equality. Shared begin/end physical runs in original SB/SE/SM are NOT unproved merely because they cannot anchor a nested conversion. XML, attribute, namespace, arithmetic or residual errors from actually reached admitted source remain Result errors, never arbitrary None. New interpretation runs after the pre-existing graph/source checks, so it does not preempt their first errors.

The admitted display grammar is the current source-qualified cached result's ordinary Word runs/text plus actual inline-control ancestry, with real nested Field occurrences treated as separate owner domains. For a complete current complex Field, follow the actual qualified begin/separate/end marker state within its captured source window, including markers sharing a physical run with outside prefix/suffix text. Exclude text before that actual begin and after its actual end from the Field display, while the existing ordinary source/body guard retains it. Select cached display only after the actual outer separate. Require complete balanced marker geometry associated with that actual typed occurrence and preserve nested ownership. A simple Field uses its actual qualified fldSimple result and unchanged fldData boundary. This is a read-only display interpretation, not a nested-occurrence anchor: actual_field_result_range and all N194 pure/shared-anchor errors remain unchanged. Do not make SB/SE/SM fall back solely because their physical marker run is shared. The source reader walks actual qualified events inside the captured Field window, not text searches. It associates each actual physical display run in source order with the existing semantic display segment and actual returned Field owner from of. Complete source/model run and text coverage is a consistency check AFTER that actual occurrence proof, never a source of authority by matching text. Wrong count/kind/owner, stale current payload or unproved projection declines qualification and retains legacy behavior. Do not parse another CT_P, project/materialize another cached owner, call a Source factory, replay the Field or alter existing checked-read effects.

The owner vector encodes the actual Field tree position and qualified container-child path, using structural roles/ordinals that remain stable when transparent physical r/text fragments split. Distinct SDTs, hyperlinks, nested Fields, rows/cells, opaque wrappers and different source owners have different domains. Names/tags/ids/text do not identify a domain. Ordered structural entry/exit and nontext/gap events become Boundary atoms, even with zero text width. Empty runs/property presence and unsupported raw payload are not dropped because they have no text. Foreign or unmodeled wrappers are opaque boundaries, never transparent text containers. XML-space text remains real text, including the space fragment in one/space/two. Preserve the old effective display semantics rather than generic XML textContent.

For each admitted physical run, obtain its ACTUAL direct rPr bytes and actual effective parent bindings from that same source traversal. Before removing any carrier from the comparison copy, call existing rdocx_oxml::properties::protected_source_residual on that selected actual rPr with those bindings. This existing bridge preserves unknown/foreign attributes and children, lexical payload/order, effective context and unsupported values while ignoring only modeled Word property roles. It resolves names through the actual namespace environment. QName-valued opaque attributes retain their lexical value AND effective context, so a changed prefix meaning cannot pass. Never infer property scope from canonical w alone. Absent rPr versus present-empty stays distinct via the Option<CT_RPr> modeled/presence state and an empty-owner boundary where needed.

Only after this complete source residual is retained may the new display comparison copy normalize revision_markers/change/revision_xml/revision_xml_positions and language_extra_attributes to their typed-modeled projection, matching the existing modeled property domain. Do NOT modify the real CT_RPr or call modeled_run_properties as an unqualified global eraser. The raw residual independently retains unknown attributes on modeled children that the typed projection can lose, foreign same-local-name children, raw revision subtrees and opaque QName meaning. A namespace-only retained i carrier has modeled italic=true and no protected residual, so it compares to bare modeled i. An i with x:flag, foreign i or unknown child does not disappear. Existing source_field metadata, property root/shell and graph guards still compare independently.

field_guard_display_eq performs a two-cursor, pointwise Unicode-scalar comparison of Text atoms. It can consume different fragment lengths only while owner, modeled property/presence and complete residual are equal and no Boundary intervenes. It does not allocate or concatenate a whole-field string. It never crosses a control/Field/container/source boundary, a nontext/gap event or a changed property/residual. Both sides must consume every scalar and every Boundary in order. Equal total text is insufficient. Physical fragments remain individually source-validated, and pending physical rPrChange owner counts remain the unchanged literal test contract. No source permission is gained from this analysis-only equality.

Thus MX's plain A domain is separate from its result-control domain. one/space/two may pointwise equal one two within that same actual result-control domain when properties/residual match. A+one two cannot be pooled across those domains. Reordered multiple controls, a moved scalar across nested Fields or a zero-text opaque event must still differ. GuardField.cached/instruction/forms/flags/nested trees/graphs remain exact even when display fragmentation is equivalent. The existing simple-to-complex exception still needs its current independent conversion-source validation and can change only its currently selected complex flag.

### Q1319 finite input-source selection

Add one substantive private method in existing SourceSnapshots, not a general XML selector or another emitted publisher:

```rust
impl SourceSnapshots {
    fn paragraph_control_spans(
        &self, paragraph: &CT_P, xml: &str,
        fields: &[(usize, usize, Range<usize>)],
    ) -> Result<Vec<Range<usize>>>;
}
```

The tuple is actual borrowed Field key, current Field ordinal and LOCAL input physical window in this exact xml. Collect it directly in the existing paragraph capture loop at:12216-12254 when its validated modeled/shared Field span and closure-growth transformation are available. This is numeric bookkeeping alongside capture_field_occurrence, not another Field source getter or reader. Keep the original local xml window separate from occurrence.bounds rebased for nested-result budgets. Do not reconstruct one from the other afterward. The raw physical-owner slice at that window must equal the just-captured occurrence.source under the existing opening-only closure shift. Require the actual current paragraph owner path, Field ordinal, input_role, story and actual same captured Field association. No fallback to an older source frame, global pointer, text match, hash or Source enrollment.

Use existing modeled_paragraph_run_spans and its actual shared-group validation. A shared physical run's prefix/suffix text is not a new SDT owner: a direct paragraph SDT cannot occur inside that physical run shell. Exclusion requires the complete direct SDT span to lie wholly within the uniquely qualified actual Field window, never merely touch its boundary. Do not weaken actual_field_result_range or its N194 strict shared-anchor errors to obtain this input classification. Input physical containment is not nested-result conversion authority.

paragraph_control_spans executes the existing direct_word_element_spans(xml,"sdt") at the original association boundary. Validate same-buffer UTF-8 bounds and current occurrence geometry. Return only genuine outer spans in original order. An SDT outside all qualified Field windows is an ordinary outer control. A partial/crossing/multiply owned span cannot be excluded. Identical aliases of one already proved shared physical Field window may be deduplicated only when actual key/ordinal/current occurrence are identical. Distinct owners do not become one because bytes match. If source windows share only a physical boundary run, no direct SDT can be inside that run-only overlap. Such a shared boundary must not create a refusal when it owns no direct SDT. Any SDT intersecting ambiguous overlapping ownership retains the existing source-association error.

Use a single ordered endpoint/control sweep. Validate the input window start/end order from actual modeled capture rather than sorting away contradiction. Maintain active candidate cardinality at each SDT start and check that its complete end precedes the selected window end and any conflicting window start. Zero/one/many disjoint windows take O(F+S). Shared-run boundary overlap adds only its actual endpoint visits, with no per-SDT scan of all Fields. Zero physical controls and zero modeled outer controls retain their old successful source behavior without demanding an otherwise unused Field exclusion proof.

Apply strict selected outer cardinality. A contradictory source/model selection returns existing Error::Other("source control ownership does not match its model") at this source-association boundary, after the old paragraph/Field capture checks and physical SDT reader. This is the existing owning error class, not a new public XML acceptance policy. Keep each actual selected source_child and self.control call in original outer index order. Earlier malformed XML/Field-source errors remain first. Unsupported ordinary source with no proved exclusion retains the old strict policy, never a filtered-count success. Controls with a malformed child plus a genuine earlier Field correlation failure must preserve that earlier failure. Do not catch a source parser/namespace error as absent proof.

Replace the single all-physical zip at:12317. Feed the SAME selected span into inherit_owner_path, inherit_part_origin, budget_holes, roots, controls and self.control. Preserve closure-growth/local-to-physical conversions exactly once, and keep every actual source namespace and lexical child unchanged. A partial selected-vector update is incorrect even if the final count passes. The resulting snapshot is operation-local and preserves existing ambiguity detection, Source/read/copy/Field effects and all budgets. No new allocation permission, model mutation or emitted interval fact is created.

### Exact literal discriminators and outcomes before implementation approval

All new controls use the existing real parse/package/SourceSnapshots/guard paths in comparison.rs::tests. No new test file, binary, helper module or mock Source replaces actual imported ownership. Small literal strings may be assembled inline within each test, with fixed Word namespace W=http://schemas.openxmlformats.org/wordprocessingml/2006/main and X=urn:F387:guard. These are named constants in this contract, not arbitrary namespace placeholders. Freeze complete test-only source/diff/literal hashes and exact selectors before OLD/FIXED execution. The existing seven selectors and44-cell contract remain unchanged.

| Proposed exact tests-module body | Literal setup and independent required result |
|---|---|
| protected_formatting_field_guard_qualifies_modeled_carriers | One complex PAGE Field with pure begin/instruction/separate/end and one result run text A. Compare `<w:rPr x:note="original"><w:i/></w:rPr>` to `<w:rPr x:note="original"><w:i xmlns:w="W"/></w:rPr>` under the same actual W/X scope. Both have italic=true, same opaque root attr, qualified display equal. Bold versus italic remains unequal. Repeat equivalent source spelling with q bound W and a local foreign w shadow, preserving exact opaque context and qualified modeled names. No lexical carrier clearing in real models |
| protected_formatting_field_guard_keeps_opaque_and_qname_facts | Independently mutate exactly one actual selected property: x:note original->changed, `<w:i x:flag="one"/>`->two, `<f:i xmlns:f="urn:foreign"/>`->different URI, unknown `<x:keep x:value="a&amp;b"/>`->a&amp;c, and `<x:keep xmlns:k="urn:one" x:type="k:Kind"/>`->k bound urn:two with same lexical value. Each actual guard pair is unequal. Raw child order reversal and nontext comment/PI changes remain unequal. A harmless modeled i declaration change alone is equal. Public original-biased opaque-delta diagnostic behavior keeps its old contract and is not replaced by arbitrary expected Err |
| protected_formatting_field_guard_keeps_fragment_domains | Genuine MX result-control one two versus independently literal three runs one, space with xml:space=preserve, two, each same italic/X. Display equal within its one control, full raw/model owner census preserved. Separate plain A cannot merge with control text. Two controls named c0/c1 with one/two versus reordered two/one, equal aggregate text moved across two distinct Fields, a nested Field boundary moved, and inserted `<x:gap/>` or comment between runs must be unequal. Absent rPr and present-empty are a separate presence case, never assumed equal |
| protected_formatting_snapshot_partitions_input_controls | Genuine MX-plus-Z, plus two disjoint PAGE Fields with distinct controls f0/f1 and ordinary controls z0 before, z1 between, z2 after. Required selected vector is z0/z1/z2 in exact physical order, roots/raw content/part origins/budget holes match each actual outer source. Field control bytes and occurrence role/path/slot remain separate. Original SB/SE/SM windows and N194 strict shared-anchor errors remain exact. No emitted interval is passed as input proof |
| protected_formatting_snapshot_refuses_unproved_control_spans | Start from those real captured source objects. Independently perturb only local test proof geometry to partial, crossing, conflicting duplicate owner, reversed/out-of-range or wrong ordinal/path/role. No exclusion may succeed. Require the existing exact source-control ownership cause after old reader errors. A zero-control shared-run case must still succeed. An extra/missing genuine outer control remains a strict source/model mismatch, not a dropped span |
| protected_formatting_guard_and_snapshot_first_errors | Actual malformed property/namespace and actual earlier Field correlation failure paired with a later malformed ordinary-control property. Assert current old first error with exact enum/cause from the reached old callable, never arbitrary Err. Missing source occurrence/unsupported geometry keeps strict legacy segment behavior and does not call a Source constructor. Prior graph/relationship error wins before new display interpretation |
| protected_formatting_field_guard_source_work_is_bounded | Zero/one/many disjoint Fields and controls, nested Field tree and repeated source scopes. Count actual event/property-residual/endpoint visits and old Field checked reads. No extra projection/getter/materialization/copy/repeat/finish/read effects. Equality is linear in actual text/atom count, source qualification linear in actual captured windows and residual bytes, source sweep linear in actual endpoints/SDTs. No constant fake counter or elapsed-time-only proof |

The complete independent no-control complex Field body used by the carrier/property rows is the following literal, under a document root declaring w=W and x=X. P is replaced only by each exact property literal listed in that row, before source authoring, and hashes bind every expanded input. It contains no shared physical marker shortcut:

```xml
<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r>P<w:t>A</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>
```

The original unchanged SB/SE/SM/MX/MX-plus-Z literals are also required, so this independent pure-marker case cannot replace their shared/control proof. For two-control and two-Field negatives, use separately qualified complete Field bodies with distinct structural positions and c0/c1 control envelopes `<w:sdt><w:sdtPr><w:tag w:val="c0"/></w:sdtPr><w:sdtContent>...</w:sdtContent></w:sdt>` and c1. Tag values are literal assertions, never owner keys. The snapshot positive's direct outer controls are z0/z1/z2, each containing one actual `<w:r><w:t>Z0</w:t></w:r>` or Z1/Z2. Field controls f0/f1 use the same exact envelope with their literal tags and `<w:r><w:t>F0</w:t></w:r>` or F1. Their independent expected physical/source vector order is z0,Field(f0),z1,Field(f1),z2, selected outer z0/z1/z2. Every ownership/path/budget assertion uses actual qualified source coordinates, never those strings as the proof.

The first-error controls also reuse the complete current drawing_field_guard_preserves_checked_failure_order fixture and exact old SourceSnapshots::body versus guard_source_body error comparison at comparison.rs:42202-42365, including the later competing graph error and actual held input. Do not replace this source-derived old cause with a chosen generic Err. Pin the existing body unchanged and include its exact positive catalogue/body in affected qualification. For deterministic direct control ownership negatives, actual two-run model against one physical run must retain Error::Other("source control has fewer physical owners than its model"), and one-run model against two physical runs retains Error::Other("source control ownership does not match its model") through the existing modeled_control_source_spans. Pair those exact prior calls with the new snapshot/guard route. Malformed namespace/attribute input uses the actual old reader's same error enum and cause before a later source/graph competitor, with the literal and baseline result frozen in the tests-only OLD packet. No new arbitrary error string is invented by this design.

The new tests' literal W/X substitution is fixed before source authoring. Each Field source is complete XML under actual current parent bindings, not a property string passed with invented context. Alias/shadow positives use the same input actual namespace meaning on both sides. Changes to foreign/opaque effective meaning are negatives. Repeated numeric ids or equal text cannot substitute for actual graph/owner paths. Per-property residuals are required even where the old whole-Field source residual strips rPr. Negative geometry controls carry no positive Source authority.

The original SB, MX and MX-plus-Z support bodies remain the actual public discriminators after the guard/source repair. Preserve their literal1/2/4/8/3/5/9 counts, both destinations, source/opaque expectations and Q195. Their present101 values are not converted to allowed failures. Repeat exact pending save/reopen and resolved second-comparison baselines with unchanged ignore flags. New private guard controls do not replace genuine public support or actual nonempty textbox leaves.

### Work, sensitivity and error acceptance

Qualification adds real read-only work. Let B be the sum of actual FieldSourceOccurrence source-window lengths actually inspected, P the sum of selected property bytes, A the emitted atom/text size and F/S the snapshot Field/window and direct-SDT count. Count B explicitly, including repeated/nested captured windows, rather than claiming one part scan when the current records contain overlapping nested copies. Each occurrence is interpreted at most once per guard tree construction, each selected property residual once, with no reparse per scalar/fragment comparison. Work is O(B+P+A+F+S), storage O(P+A+F+S) plus actual binding/residual facts. Existing namespace ancestry lookup cost remains charged, not called free. Do not allocate a full document/CT_P/cached-owner clone or concatenate a full Field text merely to qualify equality. No new whole-part/story traversal or additional checked Field getters. Existing Source/work limits and sticky errors stay independent and unchanged. Final resource/RSS/SemVer acceptance remains due, and these deterministic controls are additional LOCAL obligations.

Meaningful sensitivity sites are independent: restore only legacy full CT_RPr equality, restore only segmentation-sensitive display comparison, erase opaque property residuals, merge across one control/Field/nontext boundary, restore the snapshot all-physical zip, update only snapshot control roots but not budget holes/origins, and authorize a crossing/unproved input extent. Each must fail its named carrier/fragment/opaque/boundary/source/raw/old-error/work assertion semantically, with exact restoration and affected GREEN. Build or setup failure is not a kill. No mutant or rerun is executed by this amendment proposal.

No existing old parser/Field/graph/held-revision, namespace, descendant, source-budget or package commit guard is removed. The only intentional new successful behavior is a correctly published, source-faithful supported formatting result whose analyzed Field display differs solely by legal namespace carrier or within-domain transparent fragmentation, plus correct association of already admitted actual outer controls. A malformed or opaque semantic change is not equivalent. A fresh independent full contract pass must approve this finite mechanism and literal old-error controls before source continuation. The original old first-cause reference is the actual unchanged existing callable on the same literal, independently of the new display or partition result, not an assertion that any Err is equivalent. Scoped/static/HLD/full microscope and every final installed/Word/schema/hash49/resource/full rider remain mandatory. This proposal grants no execution or source application.

## Q1318 and Q1319 amendment disposition

Root adopted the exact Field guard and input source-association amendment on 2026-11-29 after independent contract pass1 d8bc26e2 reported zero defects, smells and nitpicks. The source-aware property residual, pointwise owned-domain display comparison, input physical Field window partition, complete consumer inventory and seven new controls are now approved contract. Proposal-stage wording above records its pre-adoption epoch. No source or execution result follows from adoption. All original A1-A12,44 cells, Q1310/Q195, nonempty leaf, work, scoped/microscope/HLD and final requirements remain mandatory.

## Q1318 and Q1319 captured parent-context implementation clarification

The approved actual inherited binding and current owner/path/slot proof may use one private operation-local SourceSnapshots association map, consumed by GuardField::qualify_display and paragraph_control_spans. Retain the actual parent namespace operand already computed in each existing capture loop before actual_root_bindings folds the first physical root declarations. Do not reinterpret occurrence.scope, which intentionally includes first-root declarations, as every sibling run's inherited scope. The existing capture_field_occurrence scope operand may carry the concrete pair of actual scope and actual parent scope without adding an argument or changing a public API. No extra per-Field prefix/paragraph scan is authorized.

Capture actual role, story, owner path, ordinal, inherited parent scope and ambiguity at that same proven association. Keep occurrence.scope and its existing consumers unchanged. Forward the new data only alongside existing proved occurrence rebinding, and save/install/reverse-restore it in the existing FieldCloneBinding lifecycle. Missing or ambiguous current association preserves the approved strict fallback, never an older frame or a new source enrollment. Count real map entries, copied path/story facts and namespace bytes in the existing qualification work/storage terms. Source and metadata facts are not a new credit or allowance.

This selects the concrete representation needed by the already approved semantic proof, without widening accepted input or weakening any guard. Add the actual first-marker-run local-shadow versus later sibling-property case and its inverse to the required namespace controls. Preserve local declarations at their actual lexical scopes. Independent source preflight must verify both capture callers, both consumers, all rebind/restore exits and actual metadata costs before compilation.


INT test-gate adoption, 2026-11-29: Q1329 completes the already required reached property/namespace cause and strict legacy comparison rows in the seven new controls. Independent source preflight1 identifies the missing discriminators. Use genuine captured operands and owning old callable causes, missing occurrence and unsupported geometry with unequal legacy segments. Preserve source/model/property/state and every old/new acceptance predicate. No product contract, Source authority or error waiver changes.


INT runtime disposition, 2026-11-29: Q1333 ordinary original-biased opaque expected-policy and Q1334 actual cached-control metadata guard findings require bounded normal remediation with strict source ownership. Q1335 corrects an invalid old-error fixture and Q1336 corrects the acquisition census for both existing snapshot producers. Retain all actual controls2 results, three new passing bodies and old drawing control, all unvisited tails and original b98 public support evidence. No opaque/domain erasure, Source credit, old snapshot removal or acceptance relaxation is authorized. Independent mechanism/source assessment and affected fresh qualification remain required.


INT mechanism disposition, 2026-11-29: bounded Q1333-Q1336 proposal review identifies Q1340 missing paired-run publisher, Q1341 legal granular receipt fan-in and Q1342 missing original-owned control entry facts. Root adopts complete concrete closure of these three points before mechanism approval or product remediation. Preserve source-only proposal49819dd4 and actual fcc failed/passing outcomes. Q1335 old-source geometry correction and Q1336 independent G/P accounting direction have no additional finding in that pass. No source, input or acceptance weakening is selected.


## Adopted Q1333-Q1342 implementation amendment

Root adopts the complete revision2 mechanism after independent contract pass2 returned0 defects,0 smells and0 nitpicks. This section is the current implementation contract for the listed receipt, publisher, interval, container, lifecycle and work policies. It replaces the incomplete revision1 proposal, including its owner-wide uniqueness assumption. Proposed names below are authorized private implementation additions, not claims that the worker already implements them. Source fcc and all actual earlier outcomes remain unchanged at adoption. No LOCAL/provider or runtime success follows. Original A1-A12 and every final rider remain required.

### Concrete operation-local representation

Use private concrete records in existing comparison.rs. Names below are proposed additions, not claims of existing callable APIs. Existing TypedSourceSelection at15701 is `{ ordinal, scalars: Option<(usize, usize)> }` and existing RunSourceSelection is the borrowed raw/typed selection pair. Retain both role-local selections, not merely the selected property owner.

`FieldPolicyAddress` owns story, actual owner_path, Field slot, nested result route and physical XML child-element path. `FieldPolicySource` owns input_role, this address, selected property raw bytes with explicit presence, and the actual parent NamespaceBindings. Its physical path selects an actual input operand. It is never the guard equality domain. The guard domain remains its current transparent structural role/ordinal sequence.

Add `FieldPolicyOwner` containing that source record, the actual source association proof, and a vector of actual typed-slot observations. Each observation contains original content ordinal, actual kind, decoded Unicode scalar length and actual selected source bounds. This is a small owned record of selected facts, not a cloned Run, CT_P, Field or control content. The existing source validates the physical selection before observations are retained. Raw bytes select opaque facts, not owner identity. A source-owned property payload contains only rPr plus its scope/presence. A control payload is specified separately below.

Metadata owns `field_policy_owners: Vec<FieldPolicyOwner>` and `field_expected_policy: Vec<FieldExpectedPolicy>`. A source-owned pool entry is interned by the complete checked role/address/association within this operation. On an existing entry, actual selected property/scope and slot facts must agree. Equal text/raw at another physical address never interns. Each receipt contains stable pool indices, not references into a popped frame or pointers to cloned model owners. This avoids copying/parsing one owner's property for each Word/Character fragment. Pool handles are append-only and local to one Metadata lifetime.

A RunProperties receipt contains original_owner and edited_owner indices, original and edited `Vec<TypedSourceSelection>` copied from the actual role-local selected arrays, selected actual raw-slot observations where relevant, reached branch choice, and the current property comparison copy including presence. Branch choice is `OriginalCurrent`, `EditedModeledOriginalOpaque`, or `IgnoredFormattingOriginalCurrent`, selected from the existing substantive branch inputs. Original raw property/context remains the residual source in each case. The receipt contains no replacement XML. The ignored branch creates a receipt only under the same admitted Field result comparison and old ignore policy, never for an ignored Field or unrelated inserted Run.

For text slots, canonicalize scalars None to that slot's actual complete scalar interval only after checking its real captured length. Some(lo,hi) must satisfy lo<=hi<=actual_length. Nonempty intervals use decoded Unicode scalar indices, never UTF8 byte offsets or a candidate string search. Keep original and edited selections independently. A text replacement may have unequal lengths and different text. Equality of their text is not a requirement for property-source selection. Raw slots and typed nontext slots keep their real kind/ordinal and whole-slot selection, not a fabricated scalar length.

A ControlPayload receipt contains actual original/edited control owner pool indices and the original selected four-part payload described below. It selects only the corresponding retained Boundary facts. It does not subsume any descendant Run receipt.

### Capture ownership and clone lifecycle

RunSource gains an optional owned policy origin. Keep RunSource::capture's existing three arguments and ordinary/ad-hoc/test None behavior. The snapshot-owned production captures at13337/13352/13821 assign origins after their current source capture succeeds. The source-only owner caller24743 does not invent one. Existing RunSource clones and property_sources carry the origin with the selected property source.

SourceSnapshots gains the proposed `field_policy_context: Option<(FieldSourceOccurrence, FieldDisplayAssociation, Vec<usize>)>` and an actual per-control origin map. tracked_field_result installs role-specific context from its already checked original/edited occurrences and actual result operands immediately before its two existing result captures. The selected result-source root and known synthetic paragraph offset rebase the XML path once. Verify actual source bounds, selected descendant bytes and live role/story/path/slot association before assigning origins. There is no complete-result text clone for this bookkeeping.

capture_result_descendants and prepared bind propagate a child context only with the existing proved child association, extending the actual nested result route. Both roles must belong to the nearest same current frame. Never assemble an original from an older frame and an edited from another. Missing occurrence/empty geometry retains the old strict legacy fallback and no display qualification or policy observations. A qualified policy origin is not manufactured to avoid that fallback.

Extend the existing Field clone binding record with the saved optional policy-context/origin-map binding for that same actual selected Field occurrence. At each existing bind_selected_run_fields/bind_cloned_control_runs insertion: read and save the prior binding, install the actual selected source occurrence, display association and matching policy origin together, and push the old triple on the existing bindings vector. On normal and error exits, unbind in reverse order, restoring the exact previous Some or absence for every map. On a partial bind failure, reverse all already installed entries before returning the old error. Never recover an origin by looking up a later clone address. A pointer remains only a live frame's local map key, not inter-input identity. Owned origin facts already on selected RunSources survive frame pop without borrowing the model.

### Full substantive publisher coverage

Introduce one substantive private appender, `record_field_run_policy`, taking actual original/edited Run operands, their selected RunSources, both role-local RunSourceSelections, the existing branch choice/current property copy, and mutable Metadata. It validates current role associations, interns the owners and appends the exact selected receipt. Its Result is the atomic owning correlation failure only for an admitted inconsistent receipt. It cannot construct missing Source proof. Call it after the reached branch's final successful publication. Ordinary comparisons outside qualified cached-Field context return without creating policy records and retain old behavior.

1. compared_run_xml at27254: keep its virtual paired-Field early delegation. For physical Runs, keep both actual sources even when modeled properties are equal, because the right origin remains necessary for original-biased opaque-only publication. Do not change which source is passed to the old physical publisher. Replace its single `selection` parameter with `selections: [Option<RunSourceSelection<'_>>; 2]`, preserving its eight-argument count. The old physical publication uses selections[0] exactly where it used selection. Record after publish_run_source succeeds. Equal modeled choice is OriginalCurrent, changed modeled choice is EditedModeledOriginalOpaque and ignore-formatting choice is the existing original choice. Derive presence from that reached branch's actual selected model/source state, including existing rPrChange property-state behavior, not output XML.
2. paired_run_replacement at31518: resolve left/right actual sources and materialize complete selections exactly as existing31540 onward. The derived inserted model uses preserve_unmodeled_run_properties at31559 or the existing ignored-formatting original-properties branch. The first inserted publication at31590 is a probe and earns no committed outer Run receipt. After the final revision-parent inserted publication, deleted publication, ID/wrapper creation and all fallible operations succeed, append immediately before final Ok at31717. It describes the inserted right selection's current policy and the actual left property source. The deleted arm remains original and receives no edited-expected mutation. When both operands are whole Fields, delegate both selections to compared_run_xml and let the actual nested result producer create its own receipts, with no duplicate outer receipt.
3. paired projected no-op return: save receipt/pool marks before projection. A tentative host projection may create nested receipts. If the old equality branch returns original_xml, discard tentative outer/nested receipt suffixes and retain only policy records justified by the actual retained original publication. For a qualified Run that requires original-current expectation, append a matched OriginalCurrent receipt from its actual inputs/selections. No children changed in a real no-op publication obtain edited-modeled facts. Keep actual nested original-owned control boundaries if the no-op retained them, through matched source control observations, not tentative output. Restore leaf/projection state through existing rules.
4. compare_control_content Run same-signature branch26594..26610: where it returns actual original source or directly publishes original after unsupported modeled-delta test is false, append matched OriginalCurrent only after successful publication. Obtain both origins from existing actual metadata.run_source operands, even if the existing `sources` local was intentionally None for unchanged modeled properties. Exact-equal unchanged operands need no change of expectation, but any emitted receipt still uses their real sources. Keep the old unsupported modeled-delta decision and error policy.
5. compare_complex_paragraph same-signature fast path22394 onward: its unsupported/opaque-only retained physical Run branch needs the same OriginalCurrent fact for each actual paired source Run. Stage those facts beside existing edits/control outputs and commit only after the whole staged paragraph succeeds. The existing source correlation/span check precedes them. The public diagnostic does not earn or select a record. Existing equal raw fast returns need no expectation rewrite, and must not claim changed modeled publication.
6. compare_control_from_xml: append ControlPayload only after current type/data-binding checks and final successful original-root restoration. The early granular sdtContent replacement returns from the inner closure and must still go through the common successful restore/append point26451..26461. Capture no descendant text as a control payload.

Granular Equal at20057/26934 supplies the actual left_raw/left_typed AND right_raw/right_typed built by merge_unit_runs. Replace already supplies both arrays to paired_run_replacement. Whole-owner calls pass [None,None] and expand actual complete selections independently. Preserve/Delete/Insert/Drop do not fabricate paired policy: deletions disappear from acceptance, inserted unrelated edited owners already have edited expectation, ignored/unchanged preserves retain existing policy. A preserved matched source with an actual old original-owned property difference is covered only from its genuine matched operands and actual selection, never by guessing its edited neighbor.

The complete compared_run_xml call census in fcc is19300,19575,20057,22458,22591,26551,26580,26934,31530. Only the two granular Equal calls supply split selections. The other physical whole-owner callers supply [None,None], and the paired whole-Field delegation forwards its existing pair. The five production paired_run_replacement callers19313/20085/22605/26612/26945 and six test calls48625/49542/55374/55461/55576/55634 keep their eight-argument shape. compared_run_xml_impl keeps its existing shape. Source preflight must challenge all fast returns against this census before implementation execution.

### Q1341 actual interval consumption, fan-in and fan-out

One edited physical owner can have several receipts from distinct original physical owners. This is legal when their actual selected edited intervals are disjoint and each receipt is backed by the real aligned group. Conversely one original owner can supply several edited owners/fragments. No uniqueness constraint on an edited owner or an original-to-edited pair is allowed. Group membership/selection comes from the existing coalesced_granular_alignment and merge_unit_runs data before publication, never from candidate ranges.

Retain the actual qualified display provenance as a parallel operation-local observation vector, ignored by guard equality. A Text observation names its actual edited owner, original typed content ordinal and half-open scalar interval, plus its interval within that Text atom. The current qualifier may coalesce several text events/physical owners into one atom. Append their separate provenance spans with shifted atom-local scalar offsets instead of throwing them away on the `merged` branch at9970. Text/CData/entity chunks belonging to one typed slot advance one source scalar cursor. Text formed by a Word special uses its real typed-slot kind and actual scalar contribution. A nontext Boundary keeps its real source event/typed-slot observation. An empty physical Run uses a distinct empty-owner property observation with explicit presence, not an invented zero-length text fragment.

Consumer validation first builds a checked physical-owner/typed-slot index from the already qualified edited expectation and its actual observations. Do not reparse the story or call checked getters. For each selected receipt interval, locate the matching edited role1 source and verify its expected guard local-role0 observation corresponds to the actual current edited story/path/slot/result association, raw property fact and effective input scope. Role mapping is explicit. A same-text adjacent owner cannot substitute. The semantic domain is checked independently against the actual original/edited selected source roles' structural result/control routes. Physical XML paths identify owners, while tag/id/metadata values never identify domains.

Within an edited owner and typed ordinal, collect all actual receipt cuts, verify bounds and ordering, and reject duplicate or overlapping intervals even when owner pairs or raw facts are equal. Do not silently deduplicate a repeated receipt. Non-overlap is between intervals of the SAME typed ordinal/owner, not across different edited owners or ordinals. Validate the producer's monotone selected-slot order within each emitted group. Indexing may order checked cuts for lookup but cannot repair an invalid producer sequence. Original selections must match their own actual selected slots and grouped owner provenance too. Reusing an original owner on disjoint fragments is legal. Do not demand equal left/right scalar counts for Replace.

Every declared receipt selection must be consumed completely, exactly once, with no missing slot, missing atom interval, double consumption or extra unassociated suffix. Every observation within a selected interval must agree with that actual physical source owner. Whole-slot selections consume the actual entire slot. No requirement forces every edited owner's text to carry a receipt: uncovered intervals keep strict edited facts, and are neither discarded nor reassigned. Empty/nontext property observations are single whole events with exact-once accounting, distinct from scalar intervals. If a qualified guard represents that actual property in both a Text atom and a necessary structural property-presence Boundary, consume one logical site and update both comparison-copy carriers consistently without erasing the Boundary's other residual facts. Unsupported display still uses the old legacy path and has no receipt consumer.

Build a staged expected display copy. Split a coalesced Text atom only at actual provenance and receipt boundaries, using a single advancing Unicode scalar-to-byte cursor per atom. Keep text concatenation, structural owner domains and all non-property residual facts. For each covered fragment replace only the modeled/presence property comparison copy according to the recorded branch and its property residual from the actual original source. Never replace an entire edited physical owner's opaque facts for one fragment. Then coalesce adjacent compatible fragments using the same semantic rules as direct qualified display construction. A fan-in produces alpha-policy text followed by beta-policy text under the same structural domain even though the input edited Run was physically one owner. This normalizes representation, not policy or text. Direct strict displays retain the old canonical merge behavior plus provenance observations, ignored by equality.

Only after every owner, domain, scope and exact-once check succeeds does the consumer install the staged expected display. A contradiction uses Error::Other("comparison cannot correlate expected Field source policy") atomically. It cannot mask an earlier graph/read/Field conversion/namespace/property error. It must not introduce a new refusal for the legal fan-in/fan-out cases. Missing origins in an otherwise admitted supported publisher are a mechanism implementation defect, not a reason to weaken source checks or silently discard a policy.

### Q1342 complete retained control payload

Replace ControlProperties with ControlPayload. Its actual original source payload contains four ordered independent pieces: the sdt opening, selected sdtPr subtree/presence, selected sdtEndPr subtree/presence, and sdtContent opening/presence. Each opening record owns its expanded element identity, ordered qualified nondeclaration attributes and decoded values, actual effective QName context and producer declaration/opaque dependencies. Keep the real retained start/empty form where it is an existing protected fact. Retain all actual non-property Boundary information outside these pieces. Neither control text nor a whole content XML clone is stored.

SourceSnapshots' actual control capture already has the original raw owner, physical selected content window and scope. Extract entry facts from that bounded existing source traversal after the relevant opening's actual reader validation. Do not search for the first matching spelling, infer content from CT_Sdt's model, or use destination_parent to interpret original attributes. The sdt opening and sdtContent opening have separate parent/local declaration contexts, as do selected metadata roots. The edited payload independently records its own source contexts. New guard facts interpret each under its own actual context, including a local prefix shadow introduced only on sdtContent.

Use the substantive private `field_guard_container_metadata(raw, scope) -> Result<Vec<String>>` for selected metadata subtrees, plus the same qualified event interpreter on the already reached two opening events. Word elements/attributes and known QName-valued attributes use existing qualified interpretation. Arbitrary foreign x:type is not assigned new QName semantics. Preserve order, values, presence, unknown complete opaque residual/context, comments/PI and invalid-attribute/namespace Results. Legal aliases with identical expanded known semantics compare equal. Unknown opaque QName changes remain protected, not globally canonicalized.

Direct qualify_display stops silently skipping sdtPr/sdtEndPr and adds their actual selected metadata Boundary facts. It also retains both actual opening-attribute facts on their existing entry boundaries. Equality domains stay structural roles/ordinals. Tag/id/alias values are payload facts only. Consumer replaces only those four selected expected facts using the original ControlPayload after a genuine matched control publication. It leaves edited content, text, control routing, type/binding validation and all unrelated boundary facts intact. Public metadata diagnostics may still be emitted but confer no authority. Root/current child namespace facts are not overwritten by destination bindings.

The control receipt is earned at the common successful final publication after replace_element_inner(original_xml,"w:sdtContent",...) and restore_owner_root. It covers both the early granular closure return and ordinary branch. No receipt before type/data-binding compatibility or from a failed child publication. A nested Run receipt covers that Run's properties, not its enclosing control opening. This separation permits nonempty controls with changed original-owned attributes and independently edited modeled text/formatting without one receipt erasing the other.

### Synthetic wrapper scope and expected-only call

Keep story_wrapper's tuple and all27 callers/bytes unchanged. The qualifier's existing first generated pre-offset Start event records its actual wrapper declaration. Mark it synthetic in the existing lexical scope stack. Actual source declarations of the same prefix shadow it with source-owned origin even if their URI is equal, and exit restores the prior origin. At a property/metadata source, exclude only the still-unshadowed generated inherited binding from interpretation context. Preserve every producer declaration, QName dependency and unbound-prefix failure. Never post-filter residual strings by prefix spelling or URI.

`reconcile_field_expected_policy(expected: &mut NormalizedPackage, owners: &[FieldPolicyOwner], policies: &[FieldExpectedPolicy]) -> Result<()>` is a proposed private substantive consumer. It recurses main/related GuardItems, GuardHost bodies and GuardField instruction_fields/result_fields/displays without another source parse. Run it after both old normalized package constructions and existing field-conversion validation, immediately before acceptance comparison. Actual guard construction/error order is unchanged. Do not call it for original/rejection, direct guard calls, missing-display legacy comparisons or ignored stories. Records must never be created for an ignored owner. A successfully created but unconsumable admitted record is the owning correlation failure, not an optional policy skip.

### Transaction, transfer, work and migration closure

Every receipt transaction saves both pool and receipt marks. Append-only handles allow truncating the suffix on error without modifying prefix records. At tracked_field_result's existing successful inner metadata transfer28603, append owner entries once, remap only inner receipt indices by the pool base and append receipts. Do not rebase by leaf output offsets. Nested physical input result paths remain unchanged. No pointer/reference into inner metadata escapes.

Paragraph transactions22524/22700, same-signature complex staged failure, control wrapper failure, paired projection failure/caught decline/no-op replacement and outer host32082..32100 restore their receipt/pool marks along with existing state. A successful host that returns nested receipts retains them once. Save leaf_capture then install/restore it through the old owner even on Err. Existing Field clone bindings restore before propagating Result. Earlier errors remain earlier. Receiver publication still commits only through the existing final operation path.

Metadata initializers1414/28579 and tests34364/36297/36384/36740/37029/37434/37745/37946/38208/38559/42235/42508/44958/45852/47739/48612/49529/50959/51197/51420/53099/55344/63673/64457/64648 initialize both new vectors empty. The actual RunSource capture/test caller census and story_wrapper census in proposal1 remain unchanged. No old getter, clone, capture producer or checked read is deleted to pay for the new representation.

Count actual retained source-property/control-entry/subtree bytes, namespace bytes, path entries, typed observations, selected fragment intervals, pool appends/reuses, staged atom splits and consumer visits at real copy/append/loop sites. Include observations appended during existing atom merges and pool copies during nested transfers. A property/control subtree is interpreted once per selected physical owner payload, not once per scalar fragment. No repeated full owner/content/story scan is permitted. One linear traversal of existing observed scalar text supplies provenance and one linear split/consume traversal supplies expectation. Index lookup may use existing concrete HashMaps. State work as actual bytes/events/selected intervals, never numeric allowance credit or free parsing.

Q1336 retains both G=guard_source_body_at guard_graphs and P=project_source_body properties_only source captures and their distinct checked-read/story/coordinate paths. Its independent G+P baseline prescription is copied unchanged. New counters require separate literal zero/one/many source facts and actual-site observations. Old qualification/getter counts and normal/error alias/restore controls remain independent. No test constant is selected from a failure.


### Adopted inherited baseline and policy controls

# Proposed test corrections and additional discriminators

All changes are prospective and UNRUN. The source-only Q1335 diff is separate from the material policy proposal. No worker is modified.

#### Q1335 exact old correlation premise

Keep the successfully parsed original package and entire Q1329 addition. Replace only PAGE-to-DATE with removal of the unique actual cached-result physical run `<w:r><w:rPr><w:i/></w:rPr><w:t>A</w:t></w:r>` from the local source passed to the old helper. The complete input model still contains the original pure five-run Field. Assert unique literal occurrence, actual5 physical paragraph runs before removal, actual4 afterward, and the original optional shared bridge None. This is contradictory negative source geometry after valid admission, not a new public input policy.

The existing source-count branch at comparison.rs33016 to33044 predicts Error::Other with cause `comparison could not correlate paragraph run owner 0: 5 physical runs from cursor 0, 4 available`. Freeze the reached direct old-callable Result independently before comparing SourceSnapshots::paragraph. The literal has no shared split source. If actual execution reaches a different setup/cause, stop and preserve that outcome instead of editing the oracle. The malformed later control attribute remains a genuine later competitor, and the entire reached-property/namespace and missing-occurrence/empty-bounds Q1329 block remains exact.

#### Q1336 separate acquisition versus qualification

Within the existing work body, add a local inline capture closure that performs the actual SourceSnapshots::body path on the real package with one of the two explicit configurations. It is a test baseline, not a product helper:

- G uses guard_graphs=true, actual story=document.doc_part_name and the actual part hash/length/body origin, exactly as guard_source_body_at. Keep actual model/source/bindings/HeldRevisions operands.
- P uses properties_only=true, guard_graphs=false, default empty story and no part coordinates, exactly as project_source_body. It receives the same source model before any guarded analysis clone.

Reset passive counters only between those independent baseline invocations and the final actual guard invocation. Save each complete F387GuardWork vector. Assert that neither direct capture performs guard display qualification, outer guard dispatch, property-residual interpretation or segment getter invocation. Assert their source facts independently from the literal and actual captured objects, then compare actual guard acquisition counters to G+P fieldwise. Do not derive an expected acquisition vector from the actual guard output.

For the existing0/1/4/16 disjoint simple Field fixtures, both G and P visit the one real paragraph. Each has one direct paragraph SDT census. Each sees N Field windows, N ordinary outside SDTs, N start and N end endpoint visits, N captured associations and zero prepared rebind/alias/restore. Captured parent scope/path payloads are charged twice. G's story payload is N times the actual part-name length. P's story is empty and contributes zero story bytes. G has N checked owner plus N checked physical reads through its real graph_owner. P has neither for this no-nested fixture, because capture_result_descendants returns before prepared owner acquisition when there are no cached child Fields. These facts follow the actual two source paths, not the failed count2 observation.

The actual guard invokes GuardProjection once. Qualification count=N, inspected source bytes equal the sum of G's actual captured windows, property calls=N, selected property bytes=N times the fixed property literal length, segment getters=N and dispatch events=20*N on the unchanged simple literal. Metadata work added for Q1334 has zero in-Field SDT property subtrees on this fixture. Existing normalized wrapping/scope growth scales from the independent one-Field literal with separately charged source bindings. No old snapshot is deleted or bypassed.

The nested fixture must use independent G and P baseline captures too. Its actual source tree has one outer and one cached child Field. Both operations may prepare/rebind descendants and charge overlapping windows. Compare each actual acquisition metric to the sum of its two independently captured values, including rebinds, story/path entries, owned/cloned namespaces and old checked reads. Do not multiply the G vector by2. For qualifications, assert one per actual qualified Field node from G's captured occurrence graph, and window bytes equal its explicit sum including overlap. Keep distinct actual Local normal/error clone alias/restore controls from the existing body unchanged. Those controls do not run the two guard captures and retain their own actual one-alias/one-restore expectations.

The acquisition vector includes control_censuses, input_windows, physical_sdts, sweep_starts, sweep_ends, association_captures/rebinds/aliases/restores, association_story_bytes, association_path_entries, association_namespace_owned_bytes, association_namespace_cloned_bytes, checked_owner_reads and checked_run_reads. Keep an explicit label array beside each fieldwise expected/observed vector so a future mismatch identifies the owning operation and metric. No trait, generic, mock account, fake constant counter or elapsed-time proxy is introduced.

#### Q1333 policy qualification

Preserve original BODY2 direct opaque negatives and the failing default b-to-i/x:note-original-to-changed call exactly. Add literal pending owner/rPrChange count1, current italic with original x:note, prior bold with original x:note, selected and all A/R after pending save/reopen, and independent policy baselines with Q195 actual second comparison. Reject retains bold/original. Accept retains italic/original. No changed x:note is permitted in either destination. Do not obtain expected XML by resolving the candidate.

Add an opaque-only x:note delta with equal italic models. It must preserve original policy and no actual new property revision. Preserve existing diagnostics independently. The receipt is earned by the actual source-biased writer branch, never diagnostics. Add two actual physical result runs with equal text but different original opaque values and swapped edited opaque values. Each destination must retain its own original property owner. One-to-many Word/Character fragments retain the same actual physical property source without cross-owner receipt reuse.

Add canonical/alias property spelling, first-marker local q shadow and inverse foreign property, actual opaque QName context, absent/self-closing/paired-empty property states, unsupported structure and a source contradiction. A receipt cannot mask changed modeled italic/bold, content, owner order, graph, type/form/instruction, residual of another owner or actual malformed source error. Missing/duplicate/conflicting receipt and an address pointing to an equal-text neighbor are exact atomic source-association negatives. A direct guard pair with changed opaque property and no receipt stays unequal.

#### Q1334 boundary qualification

Keep the original c0/c1 reordered-controls direct negative. Its metadata Boundary facts must differ even though text/cache/properties and structural domain counts are equal. Add legal namespace alias/local-shadow and redundant declaration positives with the same tag values. Add independently changed tag, alias, id, unknown child, opaque root attribute, ordered metadata children, comment/PI and effective QName negatives. Empty versus absent properties remain a separate presence control.

The public paired-control metadata change retains original sdtPr under existing diagnostic policy. Add both destinations and independent Q195 baselines, so direct strict guard facts do not accidentally turn the old source-biased public case into a postcondition error. Field-policy reconciliation must alter only that matched expected metadata boundary. Type/data-binding incompatibility keeps its original refusal before new receipt publication.

#### Gates

Freeze exact new source/diffs/literals/configuration and independent preflight before the next compiler grant. Preserve existing fcc bodies1/4/5 and old drawing body8 actual passes, the4 failed bodies and all their unvisited tails. Requalify affected bodies2/3/6/7 first under an actual fresh artifact and positive exact catalogue, then affected positive controls and unchanged original public support bodies as Root grants. Every unexpected setup/compile/semantic frontier stops before automatic repair. These are proposed cohorts, not an execution grant.


### Adopted revision2 additional discriminators

#### Revision2 discriminators

These are UNCOMPILED/UNRUN additions in the existing F387 control module/body. No new test binary/module, fixture file in product source or public API is authorized. LITERALS.json freezes complete source operands and independent policy baselines. Use the existing actual package factory, SourceSnapshots capture and public comparison/resolution helpers. Do not construct synthetic Source or policy origins in public controls. No observed result is claimed.

#### Paired text plus property/opaque change

Use paired_text_properties_opaque in Run, Word and Character configurations. Field instruction/form remains PAGE/simple, result A becomes B, bold becomes italic, original alpha opaque becomes edited changed opaque. The actual non-Field cached result branch must reach paired_run_replacement, not only compared_run_xml. After pending save/reopen require real text deletion/insertion, actual original-owned current opaque alpha, actual modeled italic insertion and rejected bold alpha. Preserve current/prior/source property presence and exactly the existing text/property revision structure prescribed by that reached branch. Freeze owner/kind/ID counts from the existing grouping and branch, independently of candidate success. It is not a requirement to manufacture rPrChange where the old text-replacement writer emits insertion/deletion instead.

Resolve selected and all Accept/Reject on separate reopened pending packages, compare to the frozen independent baseline and perform actual Q195 second comparisons. No changed opaque note in either destination. Keep direct original-versus-edited raw opaque guard negatives strict. Omit only final paired receipt in a sensitivity: the acceptance policy mismatch must return, without changing the old physical writer.

#### Legal fan-in and fan-out

Use fanin Word and Character exactly. Two original physical result owners carry alpha and beta respectively, while the edited physical owner is one Run. The expected scalar policy sequence is alpha four scalars then beta three scalars. Real Word typed selections are [0,3),[3,4),[4,7) of edited typed ordinal0. Real Character selections are seven one-scalar intervals. The first two select distinct fragments of original owner0 and the last selects original owner1 in Word mode. Character positions0..4 use owner0,4..7 use owner1. These are decoded scalar coordinates, not output offsets.

Require actual group/selection observations before publication and consume all seven scalar positions exactly once across that real group partition. Actual old grouping may coalesce adjacent selections of the same physical owner pair where its existing configuration permits it. A single receipt may therefore contain several actual selections. Freeze the old group/count outcome from the real aligner before changing the policy appender. Do not require a fabricated fixed receipt count, a fixed output Run cardinality or one receipt per scalar if the existing grouping coalesces. Current/prior actual property revisions remain the old grouping's count and shape. The independent Accept baseline has two policy runs and Reject has the two originals. Qualified display equivalence must accept the same fragment semantics after canonical merging. Neither beta on `one ` nor alpha on `two` is permitted.

Use fanout with one original property owner and two edited owners, retaining alpha on both actual edited source slots. Exercise both Word and Character and identical actual Q195/A/R lifecycle. Also keep the inherited one-to-many control in its original location. No receipt may be deduplicated just because one owner or pair repeats.

Negative sensitivities: overlap [0,3) with [2,4), repeat a receipt, omit one interval, leave one declared selection unconsumed, exchange owner0/owner1 on equal text, use an interval outside its real typed slot, use another current Field/control domain, or try a byte cut inside a Unicode scalar. Each is a private receipt-correlation negative with atomic expected-copy failure, never a new ordinary publication refusal. Include a literal `é🙂 ` text variant to distinguish scalar from UTF8 byte coordinates, with separately frozen actual typed source selections. Add a Text/CData/entity split of the same decoded slot to prove provenance remains complete across current atom merging. Empty Run/property presence and Word-special tab keep their real event/slot classification and old strict boundary facts.

#### Both retained control openings and real contexts

Use sdt_entry and content_entry independently. They contain nonempty text A and unchanged control tag/type/binding. Direct no-receipt guard pairs are unequal, while public pending/reopened destinations retain the original opening attributes, using the independent frozen original-policy baselines and Q195. These are separate from sdtPr tag-only changes. Keep the inherited c0/c1 reordered-control negative and all old metadata/presence/opaque controls.

Use nonempty_alias_control in all three configurations. Original control owner uses w=W. Edited q=W is declared on the actual control while w is locally foreign. The actual original and edited sdt/sdtContent contexts are interpreted separately. The additional_direct_alias_positive has equal known facts and equal opaque values under this legal alias and must remain equal. Add the inverse role arrangement, original q=W with local foreign w and edited canonical w=W, with the same independent original-biased baseline. Repeat with the foreign w shadow declared only at sdtContent, and a redundant q declaration only on tag. No root-level alias guess is allowed to stand in for a child-local context.

Separate strict negatives: changed opaque x:note, changed effective QName dependency under an actual foreign attribute, foreign same-local sdt/sdtContent/tag, unknown child, metadata order/comment/PI, absent versus empty property slots and changed known tag/id/alias. Public compatible aliases remain legal. Type/data-binding incompatibility still fails in its actual old branch before a receipt. Preserve ordinary nonempty control text/model edits independently of entry metadata.

#### First errors, work and source binding

Q1335-TEST.diff is copied byte-exact. It removes one unique literal result Run to expose the source-predicted old5-versus4 cause. It preserves the whole Q1329 addition. Actual runtime may not change its prediction on an unexpected setup/cause. TEST-CHANGES-INHERITED.md's Q1336 G/P prescription is unchanged. Extend work observations only at actual new origin/pool/fragment/scope/copy/consumer sites. Zero-Field input must create zero policy owners/receipts. One/many/fan-in/nested tests independently count actual selected owners and interval copies without erasing either old G/P producer.

Malformed rPr/namespace actual errors, later competing marker errors, missing occurrence/empty bounds strict legacy, current/prior properties, full old A1-A12/44 getters/budgets, failed fcc epochs and all original public/support controls remain mandatory. All sensitivities require restored source requalification. Root controls every compiler/runtime cohort. END.


## Q-S961-INT-1350, F-X387 independent Field metadata policy carrier

Implementation source closure finds that retained SDT opening attributes also survive in GuardItem.content_metadata field facts, independently of GuardField display Boundaries. field_source_metadata at comparison.rs:9047 retains non-run SDTs, protected_source_residual at9072 records their actual opaque facts, SourceMetadata::run at9277 carries them, and GuardItem equality at10384 compares them separately. Root adopts the smallest genuine source-owned per-fact policy join for this existing protected carrier as well as the selected display facts. Retain complete original ownership, exact matched input domains, namespace meanings and old strict direct/rejection behavior. Do not clear the field residual, delete a guard path, read candidate XML as authority or grant extra Source/work. The amended creator/consumer/fact partition and controls need a different independent contract review before affected implementation. Preserve production fcc and all actual failed/pass epochs while the amendment is resolved. The existing S96.1 F-X387 story owns this source finding.


## Q-S961-INT-1357, F-X387 simple Field control residual partition

Q1350 source closure finds that the lower residual interpreter has no fldSimple/sdt owned route, so a direct control inside a simple Field is one opaque legacy fact including its content. Four payload-site indexes alone cannot safely partition the mandatory simple-field literals. Root adopts an explicitly source-qualified alternate typed-control decomposition with strict remainder and full opaque contexts, used only with the actual supported display/source proof. Preserve the legacy view for unsupported or unproved input, every nonpayload fact and current error priority. Retain the existing lower interpretation rather than guessing sites from residual strings or discarding a whole opaque fact. Any necessary additional bounded interpretation must disclose its real traversal, namespace, allocation and timing costs, without a hidden whole-story scan or new Source authority. Concrete parser/node ownership and both consumer joins require different independent contract review before code. The existing S96.1 F-X387 story owns this source finding.


## Q-S961-INT-1361, F-X387 metadata projection ownership chain

Independent material contract pass1 D1 finds that proposed field_source_metadata receives an immutable optional FieldMetadataProjection while its two mandated source_child_observed calls require mutable recording. The same proposal ambiguously makes the projection own XML while source_without helpers also return owned String under a no-full-text-clone requirement. Root adopts one concrete coherent sparse-sidecar or owned-result ownership chain, with explicit mutable access, returned XML transfer, child call sites and copy-out. Preserve actual-source custody, strict residual remainder, complete dual consumer policy, G/P/error/work semantics and all controls. No code may implement this affected mechanism until a different independent assessment closes the amendment. The existing S96.1 F-X387 story owns this finding.


# F387 Q1350, Q1357 and Q1361 proposed normative amendment

NONAUTHORITATIVE normal contract remediation. This amendment is not applied, approved, implemented, compiled or executed. I authored the earlier F387 implementation and source-discovery packet. I do not independently review this proposal. A different contract review and Root adoption must precede affected code application. The current sole plan is the exact prefix of FULL-PLAN-PROPOSED.md. All revision2 receipt, interval, namespace, lifecycle and inherited acceptance provisions remain required except the explicit Q1350 representation/caller additions and Q1361 sparse-sidecar ownership correction below.

## Selected minimum and material scope

Select structured source-site observation in the EXISTING lower protected residual reader/emitter, with a narrow additive Rust observation bridge for Field controls. Do not duplicate that parser in Native, parse formatted fact strings, run another full owner/source scan, add a callback/trait/generic observer framework or infer payload ownership from a tag/id/value. Native-only postprocessing cannot safely attribute the existing flat residual strings to an actual source control, and the existing lower reader already owns the necessary node, event, namespace and emission facts.

Existing public protected_source_residual keeps its signature, ordinary Result order and byte-exact Vec<String> output for ALL its current callers. The one new bridge uses the SAME parser and SAME legacy emitter. It returns that exact legacy vector plus source-addressed selected-control observations. The new bridge is pure source observation, not a Source constructor, owner/role proof, map, Original grant, quota, budget or namespace permission.

This is a material expansion from comparison.rs-only implementation scope. Add existing crates/rdocx-oxml/src/properties.rs, its existing test module and the explicit Rust API below. Existing lower text.rs root_attribute_value_prefixes is reused crate-privately without modifying its public interface. No new file, module, crate, feature, trait or generic is selected. Only properties.rs and comparison.rs need product changes for Q1350. No Python/CLI method, parameter, default or return signature changes. The old comparison physical publishers remain the revision2 publishers, unchanged by this amendment.

## Concrete additive Rust interface

Add the following doc-hidden pure observation types and function under the existing properties module. All returned data is owned. Input buffers and caller frames are not borrowed by the result. Its fact strings, like the existing helper's strings, are opaque internal comparison identities, not a persistent interchange format.

```rust
pub fn protected_source_residual_with_field_controls(
    xml: &[u8], inherited_bindings: &[(String, String)],
) -> Result<FieldControlResidualObservation>;

#[derive(Debug)]
pub struct FieldControlResidualObservation {
    pub facts: Vec<String>,
    pub controls: Vec<FieldControlResidual>,
    pub partitions: Vec<FieldControlResidualPartition>,
    pub work: FieldControlResidualWork,
}

#[derive(Debug)]
pub struct FieldControlResidual {
    pub path: Vec<usize>,
    pub source: std::ops::Range<usize>,
    pub anchor: usize,
    pub ordinal: usize,
    pub partition: usize,
    pub pieces: [FieldControlResidualPiece; 4],
    pub partitioned: bool,
}

#[derive(Debug)]
pub struct FieldControlResidualPartition {
    pub source: std::ops::Range<usize>,
    pub legacy: Vec<std::ops::Range<usize>>,
    pub core: Vec<String>,
    pub controls: Vec<usize>,
    pub modeled_nodes: Vec<Vec<usize>>,
}

#[derive(Debug)]
pub struct FieldControlResidualPiece {
    pub source: Option<std::ops::Range<usize>>,
    pub facts: Vec<String>,
    pub modeled: Vec<FieldControlResidualModeledValue>,
    pub empty: bool,
    pub child_event_ordinal: Option<usize>,
    pub namespaces: Vec<(String, String)>,
    pub declarations: Vec<(String, Vec<u8>)>,
}

#[derive(Debug)]
pub struct FieldControlResidualModeledValue {
    pub path: Vec<usize>,
    pub parent: String,
    pub local: String,
    pub key: String,
    pub encoded: Vec<u8>,
    pub decoded: String,
}

#[derive(Debug)]
pub struct FieldControlResidualWork {
    pub read_events: usize,
    pub nodes: usize,
    pub emit_visits: usize,
    pub control_sites: usize,
    pub path_entries: usize,
    pub attribute_bytes: usize,
    pub namespace_bytes: usize,
    pub payload_source_bytes: usize,
    pub legacy_fact_bytes: usize,
    pub qualified_fact_bytes: usize,
    pub partition_core_bytes: usize,
}
```

Each range is half-open. partitions owns the exact legacy substitution units. Each control names its containing partition index, and that partition lists every nested selected control. modeled_nodes records only actual source paths classified as modeled by the alternate emit. It does not confer owner authority. core is the complete nonpayload protected remainder at a partition-relative structural path. There is no namespace-filter or candidate-value authority in this type.

source ranges refer to the supplied xml bytes, excluding the lower helper's internal residual wrapper. legacy ranges refer to indices in facts, not XML byte positions. anchor is a fact insertion position in0..=facts.len. ordinal is actual source-control preorder within this one input. path is physical child-ELEMENT ordinal path within the supplied XML forest, excluding the residual wrapper. Attributes, comments and text do not increment an element path component. child_event_ordinal separately records actual direct-child event order, including retained whitespace/comments/PI, so moving metadata around an intervening event cannot become equal.

Four pieces are fixed in this order: SDT opening, first actual direct qualified Word sdtPr subtree/presence, first actual direct qualified Word sdtEndPr subtree/presence, first actual direct qualified Word sdtContent opening/presence. An Empty metadata element is present. A later same-local Word metadata occurrence is NOT selected by this piece and remains protected ordinary residual. Foreign same-local nodes are never selected. For nonempty controls the content opening must agree with the existing actual SourceSnapshots content selection and its successful ownership checks. No new missing/duplicate-control admission rule is created.

An absent piece has source=None, empty=false, child_event_ordinal=None, an explicit absent semantic fact. A present piece records its real Start versus Empty form as source proof. Include that form in semantic facts only where the previous protected grammar already protected it, such as an opaque sdtEndPr root. Do not newly distinguish equivalent known tag Start/Empty spellings that the actual model and legacy guard normalize. Absent versus present metadata remains the explicit adopted presence distinction. Metadata order and presence are facts, not domain keys. No text or complete sdtContent subtree is stored as a payload. declarations retain the selected piece's actual declaration names and encoded values for source proof. namespaces retain its actual effective input bindings in prefix form, with empty prefix for default and no xmlns: decoration, following the existing residual scope representation. Do not remove any of that old opaque map. Guard equality uses the precise semantic/dependency facts below, so unused known namespace plumbing may be equivalent while the actual producer declarations remain recorded and physically preserved by the unchanged writer.

The work fields are measured at the actual existing read, node append, emitter visit and owned copy sites. They confer no work allowance. No limit, reset, Source identity or private test tuning is exported. No materialized output is a credit-bearing input. Public construction/mutation of a plain observation cannot manufacture a private Native policy origin because Native binds only its own actual source read and source-projection record.

## One parser and one actual source traversal

Factor the CURRENT protected_source_residual body into one private concrete read/emit core with a private Legacy versus FieldControls mode. The existing public facade selects Legacy. The new facade selects FieldControls. This is one real parser with two actual consumers, not copied loops or a reusable visitor framework. Legacy mode preserves every existing classifier, scope, default-container decision, source fact string, previous-sibling label and output order.

The reader at properties.rs820-955 unconditionally builds ResidualNode/ResidualItem for descendants, attributes and raw events even below an unknown root. Its old emitter1085-1151 alone stops descent at an opaque node and emits its raw span. Thus this selected alternative uses actual already available descendants, not an assumed tree or a second interpretation of bytes with another XML reader. Text/CData/GeneralRef events currently have a legacy modeled Boolean derived from the old node.text. FieldControls mode records a separate alternate modeled Boolean at that SAME event site, from its alternate parent state. Never reuse a false legacy flag as a reason to omit a text event or reparse the raw event later. The reader already builds ResidualNode/ResidualItem with actual source ranges and effective scopes. FieldControls mode additionally retains selected full ordered attribute observations, including modeled values that Legacy currently discards, and physical element/event positions. Capture these while the SAME actual attribute loop decodes them. Do not decode a second time or read a skipped metadata subtree with another XML reader. Keep namespace decoding in its old position after the reached attribute loop. The observer's fields do not replace ResidualNode.known or the existing modeled-value classifier.

During the SAME legacy depth-first emit, retain the exact output-index ranges and source-node identity for each candidate partition. Do not infer them from a formatted string. The public legacy vector is ALWAYS emitted with its unchanged known flags. A second, counted emit over the existing node tree produces only the candidate partitions and their payloads. It performs no XML read. Candidate control roots are actual expanded Word sdt nodes, with source paths. A candidate is not an accepted Source/control merely because the lower reader observed its spelling.

The real simple-field seam is material. properties.rs1027-1060 has no (fldSimple,sdt) modeled edge, so the old emitter can produce ONE opaque fact for the entire nested control, not four independent opening/metadata facts. comparison.rs32796-32853 selects only direct depth2 Runs, so field_source_metadata9047-9078 does not remove those nested Runs. The older fragment-domain fixture at33415 uses a complex Field with a sibling SDT under the paragraph. It is not proof that this simple route is already partitionable. A range-only subtraction would either leave the new public cases broken or delete unrelated content. Neither is selected.

Select a concrete alternate partition at the actual control root, with its exact old fact ranges, core remainder, selected control indices and modeled-node coverage. The same read records an OPTIONAL second known-parent state rooted at that candidate sdt. It reuses residual_owned_attributes/residual_owned_value and the existing text/model roles, without modifying the legacy known state. Only the candidate root resets that state. Unknown descendants stop it exactly as in the old interpreter. Nested controls reached through the known sdtContent grammar share the maximal candidate partition. A Word sdt reached through an unknown foreign ancestor does not reset it and earns no separate partition. Controls inside selected metadata are part of that metadata payload, not independently selectable controls.

At the existing attribute loop retain actual expanded name, lexical key, encoded and decoded value plus the second modeled Boolean. Compute it from the same already decoded attribute and existing classifier. No second decoder or new schema parser runs. ModeledValue records expose the actual physical path, parent/local/Word-attribute key and its already decoded/encoded value. Their namespace is actual qualified Word by construction from the existing resolver. No fact-string parsing is allowed. Capture ONLY the already defined modeled Word metadata attributes, not guessed foreign values. Known modeled metadata scalar values are supplied from the already admitted typed model and its existing normalization when Native binds the site. The lower observation supplies the exact source token and already decoded proof, not a new typed constructor. Invalid/unrecognized values remain protected residual facts. Namespace decoding stays in its old order. Any observation consistency failure stays pending until the entire reached legacy Result succeeds.

The alternate emit routes every actual node/event/attribute to one of exactly three destinations: the four selected payload pieces, the strict core remainder, or the already existing typed/model/display guard. modeled_nodes lists the physical paths used by the third route. Native must prove those nodes belong to the same actual typed cached owner/control and were covered by the existing successful display qualification and model guard. It cannot use candidate output, a later parse, tag values or a guessed path to grant this proof. Existing qualify_display's ordered source walk supplies the path concordance, without another reader/getter. Nonselected modeled values remain guarded by the unchanged scalar/model/display facts. Any source event, property, attribute or child not represented there remains in core with its OLD encoded/raw/context protection. This is source-site decomposition, not whole-Field erasure.

For an old opaque control fact, core is the alternate residual for everything outside the four selected pieces. Known structural element names are qualified identities, with actual typed structural domains and ordered modeled content remaining independently guarded. Unknown attributes/children/revisions/comments/PI preserve the exact old effective maps and raw/encoded facts. A child that remains unknown under the alternate known-parent walk is emitted as one complete opaque subtree, including its untouched inner bytes. Do not recursively reinterpret that opaque child. The root's old opaque lexical attribute identity remains recorded for unknown attributes. An observation must not silently change its source classification to drop a lexical distinction. Selected metadata with known modeled scalar semantics retains the explicit approved value normalization, presence and ordering rules. This material refinement corrects the incidental opaque-parent barrier only after genuine typed-owner coverage, not the conservative policy for actual unknown data.

A partition's legacy ranges may encompass its entire old opaque fact. They can be replaced ONLY by the complete core PLUS all its selected payload cells PLUS proved existing modeled coverage. Omitting any of those three is a correlation error. An unqualified or partly covered partition leaves the ENTIRE old fact in place and creates no policy target. The public known-only shadow-alias positive requires that successful typed coverage. It must not be credited merely because an alternate lower view compares equal. The exact old opaque-map-changing alias pair stays negative even with complete typed coverage, because its actual opaque attributes retain their unequal complete contexts.

Partitions, rather than individual nested controls, own legacy ranges. Distinct partitions have disjoint in-bounds ranges and source extents. Nested controls share one partition and have distinct payload sites/domains. Each selected piece is owned once. An ordinary known control whose facts are already separable uses the same representation, with a core containing the unchanged nonpayload remainder and modeled coverage proof. Empty ranges consume no fact. There is no deduplication or formatted-string search. Unrelated facts outside a partition remain byte-identical. The original legacy vector is retained only once, and no second complete qualified Field vector is stored.

## Qualified payload interpretation and conservative opaque context

INT explicitly selects a material correction to revision2's additional_direct_alias_positive classification. KEEP that exact old original/edited pair and classify it as a strict direct NEGATIVE. It has foreign x:note attributes on both selected openings while w changes from Word to foreign and q is added. The existing protected source grammar deliberately retains the COMPLETE effective map for these opaque values. There is no schema proof that x:note ignores those bindings. Calling this exact pair equal would weaken the adopted conservative source policy. It has not passed and is not deleted.

Add two genuine independent positives. The known-only shadow pair has only modeled Word metadata and ordinary text, with foreign opaque opening attributes removed from BOTH direct operands. The opaque alias pair retains the original opaque values and supplies IDENTICAL complete actual q/r/w/x maps on both source controls, using q for Word on one and r for Word on the other. Both maps include q=Word, r=Word and w=foreign. They therefore test a real element alias without changing the meaning envelope of an opaque value. LITERALS.json freezes all three complete pairs. These direct classifications do not change the required public matched original-biased alias lifecycle, which uses genuine receipts and both carriers.

Use the original namespace meanings from each actual node. Known Word names compare by expanded name and existing modeled scalar normalization. Reuse ControlScalar for alias/tag/id semantics, including the actual numeric id normalization. Source-proof observations retain complete ordered attributes, encoded values, form and declarations. Known modeled attributes may use the same ordering/value equivalences as the existing typed model. Do not create a stricter lexical distinction for01 versus1, modeled attribute order, or equivalent known tag Start/Empty spelling that the model and legacy guard normalize. Metadata CHILD order, explicit absent/present payload and every previously protected form remain guarded.

For all actual foreign opaque attributes and complete unknown subtrees, retain the OLD FULL effective namespace map and all its protected lexical/encoded/source facts. Do not infer that a prefix is unused from the attribute's spelling or scalar value. Do not add QName-token grammar for x:type, x:note or any other arbitrary foreign attribute. The existing known namespace-valued MC/xsi policy in text::root_attribute_value_prefixes remains available for its already defined roles, without broadening it to foreign attributes or relaxing their old conservative context. Unknown/unbound/invalid values that previously survived as opaque remain so, with no new datatype/schema refusal.

The observer's qualified payload and strict partition core are emitted from the SAME ResidualNode tree, with a piece-relative structural fact path rather than the enclosing Field's incidental raw prefix. Known modeled metadata source values use the explicit ModeledValue records, not formatted-fact decoding. Native canonicalizes only the finite existing ControlScalar and CT_DataBinding values from its actual admitted control model after verifying the matching original source token/path and current typed slot. Existing protected opaque facts are emitted by the same private emitter with their complete context/raw descendants. Word-looking unknown elements do not become modeled. In particular an unmodeled retained sdtEndPr remains a complete opaque piece under the current classifier. Selecting it for original-owned policy does not prove arbitrary prefix or context changes equivalent.

Legacy whole-vector emission and the selected piece-relative emission are distinct counted emitter visits over one parsed tree, not two XML readers or one parse per fragment. Store no second complete qualified Field vector. Known redundant namespace plumbing can be equivalent only where the existing modeled grammar permits it and no protected opaque context changes. Actual producer declarations remain recorded and physically preserved by the unchanged writer.

Control payloads in qualify_display come from these prior source-bound observations, before story_wrapper adds its private generated binding. They therefore do not acquire that synthetic binding at all. Revision2's separate origin stack for its remaining run-property walk stays required. Never remove a source binding by prefix spelling/URI, and never label source-local declarations as synthetic merely because their values equal a generated one.

## Private Native creator and projection mapping

Keep field_source_metadata's current error and read order. Simple form first validates its unique actual Word fldSimple, processes direct result Runs in their old order, then processes the shell. It still concatenates shell facts before collected Run facts. Complex form still makes its one whole-view residual call. Replace each existing protected_source_residual call INSIDE this private function with the new observed bridge, not another call beside it. No old protected-reader call elsewhere changes.

Change the private result to FieldSourceMetadata containing the exact legacy vector plus source-owned control sites. SourceSnapshots.fields stores an Arc<FieldSourceMetadata>. Its existing field_source_facts adapter continues to return only the exact legacy facts to comparison dispatch and old source/correlation predicates. No equality shortcut is weakened. FieldSourceMetadata additionally owns the immutable maximal partitions, with selected payloads and modeled-node coverage. Their input paths and partition-relative emitter paths are distinct units. The two production insertion sites at comparison.rs13314 and13844 and the test at47273 migrate to the concrete result. Prepared bind12840, FieldCloneBinding.facts13914/13941, reverse restore14082 and field_source_facts14142 carry the owned complete record. No pointer/reference into a popped frame is retained.

The observer's XML paths are not guessed to equal input-owner paths. Extend the ALREADY executing source_without_text_properties and source_without_run_root_attributes readers to retain the actual selected control start tokens and original physical paths before their existing edits. The existing returned String is the sole owner of the resulting XML. The separately owned FieldMetadataProjection contains only a sparse source-projection record for those selected tokens, view transforms and the actual origin descriptor. No XML String, source buffer or borrowed XML slice is stored in it. Its original/copy/synthetic distinctions and actual source-range boundaries are explicit. Actual control openings are not removed by run-property or run-identity projection. Preserve the original element path while edits change byte offsets.

The actual source_child4185-4230 scanner has68 textual call sites and an unchanged existing interface. Select one substantive private core, source_child_observed(parent: &str, span: Range<usize>, projection: Option<(&mut FieldMetadataProjection, usize)>) -> Result<(String, Option<usize>)>, by moving that EXISTING scanner body without copying it. Existing source_child keeps its two-operand interface and delegates to this core with None and maps the successful tuple to its XML member, preserving all68 existing call sites and original test bytes. Only the two reached simple-field extraction calls inside field_source_metadata select the projection operand. This is an explicit private compatibility factoring, with two existing consumers, not a new forwarding helper/framework or another source scanner. The new substantive core records the actual selected start/end, resolver bindings and input declaration origins while its existing loop runs. Its original namespace/read/source_fragment Result order is unchanged. The optional observation stores no full parent copy. The tuple contains the unchanged old owned child String and an optional scalar child-view handle, never a reference into the sidecar. The explicit input-view handle distinguishes the shared field_xml parent from each result Run and from the later shell. field_source_metadata takes ownership of its optional sidecar, making both required mutable reborrows callable.

At that existing namespace-closure producer, retain its real selected parent span and actual opening growth in a concrete private FieldMetadataProjection record. The existing source_fragment call supplies the closed child, whose unchanged descendants and total length change determine the exact opening-growth transform. Record it from that actual producer output, not by searching for a lexical opening. The projection carries the original owner's namespace-origin descriptor and tracks source-local declarations at the already executing Start/End events. The scanner's own generated scope/w binding is explicitly tagged producer-owned when created. It is never classified by URI/prefix equality after the fact. Opaque payload contexts use complete REAL original effective maps, while any additional generated closure binding is kept separately as producer proof. Old legacy facts still retain their exact old context representation. No real source-local binding is removed, and no unsupported alias input receives invented authority. Descendant bytes are unchanged by that closure. Map the already observed start token through the actual selected span and original opening, not by searching for identical XML. At the simple-field shell's existing direct-Run removals, rebase retained start positions using those actual known removals. At final shell-first/Run-facts concatenation, rebase the OBSERVED FACT indices by checked vector lengths. Do not apply leaf output offsets to metadata sites. This extends existing transformation readers/producers, not their traversal count.

The projection helper must retain source addresses only for actual selected control roots/pieces and necessary edit boundaries, plus the active depth stack. It must not create an all-byte map or clone complete Field/control content. Namespace closure does not declare its generated bytes to be original input. The projection does not add a resolver scan/copy at a new namespace site. Its unchanged namespace-meaning transform and the lower reader's existing node scope supply the actual context. Match each observed control token to its preserved original source token through that explicit record, then bind it to the revision2 FieldPolicyAddress, actual role/story/path/slot/result route and current checked Field association. Require selected descendant bytes and real scopes to agree. A missing or contradictory projection refuses policy correlation, never picks an equal-text neighbor. Unsupported/missing occurrence/empty geometry retains its old strict legacy route and no selected policy sites.

The old compare_field_xml retained fast return needs no new getter, blind receipt or branch repair. For an eligible modeled control, Field::PartialEq at lower text.rs8911 compares the actual ordered CT_Ps. CT_P has derived PartialEq at17629 and CT_Sdt/CT_SdtPr include their complete properties, raw RootSlot/PropertySlot lists, opening attributes and content state at content_control.rs178/1296/1304. New canonical known payload facts must be precisely those existing modeled values and structural presence facts. Remaining opaque source distinctions are already covered by the exact legacy field facts, including complete scope. Hence same actual model plus same legacy source facts implies the same new canonical payload comparison view. A source without that actual typed control ownership is not eligible and keeps the old whole residual. There is no new predicate that reaches another checked read. The lower/Native controls discriminate this implication using id01/1, modeled attribute order, known tag Start/Empty and absent/empty Source slots. Do not add a comparison fact that neither the actual model nor the legacy protected source represents. Source proof still retains the full original ordering/form/encoding observations.

The same qualified payload and actual coverage decision created here supply the revision2 display-control boundary facts. qualify_display uses the retained source-bound observation for that actual control, rather than invoking another container parser. Its actual source scan and structural domains remain. The helper field_guard_container_metadata becomes the substantive lookup/validation of this captured payload for a current qualified source, not a duplicate XML interpreter. Metadata/tag values never become equality-domain keys. Run-property qualification and all interval provenance obligations remain unchanged.

### Complete source coverage and fast paths

The alternate model coverage is not a new equality fallback. guard_source_body_at10892 explicitly sets guard_graphs=true, while the ordinary producer source capture does not. Only in that actual G acquisition, at graph_owner12612, the existing reached cached_result_owner_projection or cached_result_physical_runs acquisition already supplies the actual typed cached owner used for graph capture. Retain only the selected control/run physical paths and current model-role coverage during that same acquisition. Do not call either getter again. For an ordered owner the existing successful qualify_display source walk aligns those paths to its actual domains and selected source openings. For the physical-run legacy route there is no invented control owner. A control under an opaque/unrepresented model path cannot be promoted. Record absence rather than assigning a guessed Source. This is one owned path proof per actual G input owner/slot, shared by its display and independent metadata consumers, not a model-to-XML reparse. Do not call graph_owner in P simply to populate it. A P snapshot retains source observation/projection without automatic qualified coverage. The revision2 original policy owner is bound only by the reached publisher's actual original typed Run/control operands, Source occurrence/association and original-root publication proof. Its four payload values are validated against that actual original typed CT_Sdt at the existing paired/common retained-control branch. It does not need or receive a reconstructed entire G core. The expected G target performs its own complete partition/model coverage proof before any dual-consumer reconciliation. This distinction preserves independent G/P accounting and forbids a false fallback from missing P coverage to an extra checked getter.

The concrete G retention seam is the existing graph_paragraph12513-12526 accepted_run_paths walk and graph_links12458-12491 / graph_control_links12493-12510 traversals. These already visit the actual accepted run paths and real CT_Sdt references. Add a final Option<&mut FieldControlModelCoverage> argument to graph_paragraph, graph_links and graph_control_links. The graph_owner Some(owner) call supplies a fresh local accumulator and stores its OWNED result beside the same FieldSourceMetadata/occurrence key. Every other graph_paragraph entry, including ordinary graph_cell, graph_control and graph_body, passes None. Recursive graph_links/control_links reborrow the same accumulator, retaining actual typed path segments and matched control slots during the existing loops. No new graph walk is called. graph_runs and graph/link outputs are unchanged. The physical-run-only graph_owner arm records no control coverage. The accumulator owns model-role/path/scalar/presence facts needed to compare the selected existing typed metadata, not cloned full owners or raw control XML. Path transforms retain actual AcceptedRunPathSegment/control slot coordinates separately from lower physical element paths and join only through the current occurrence/ordered source walk. This precise operand extension is material private scope, not an asserted currently existing API.

Each modeled_nodes path must be matched once by that existing admitted source/model walk, including known text/scalar/property roles that the old alternate residual intentionally omits. A native projection record carries the actual source path, observed lower path and captured physical owner path together, with the real role/story/slot/Field address. There is no arbitrary equality test against raw strings. Extra unknown attributes on any otherwise modeled node remain strict core/payload facts with complete old context. A property projected away by source_without_text_properties is accounted by the unchanged independently modeled/run-property guard and the original source edit proof, not by an absent node in the lower view. A failed or ambiguous join never enables a partition. For supported typed cases the join is mandatory and must succeed, not a new expected refusal.

The old compare_field_xml same-source fast path still tests exact legacy source facts and actual Field model equality. It does not acquire a receipt merely because new qualified facts happen to compare equal. Where a genuine existing original return is selected, revision2's explicit retained-original receipt rule applies with the same already captured origin. Known-only alias pairs with different legacy raw facts may use the ordinary compared publisher, not a weakened early predicate. A direct guard has no policy receipt and must compare both the strict core and all four pieces, including every opaque context. Therefore the corrected opaque pair remains unequal in both channels, while a successfully bound known-only pair can compare by existing modeled/qualified facts. No source-only lower observation is sufficient for a public success claim.

## Concrete private records and call signatures

Use the existing private NamespaceBindings and revision2 FieldPolicyAddress. FieldSourceMetadata owns legacy: Vec<String>, controls: Vec<FieldControlSourceSite>, its maximal partition records and projection: Option<FieldMetadataProjection>. The projection is moved into this final immutable record after all old reads and checked fact rebases complete. Source sites use scalar token/view handles into this same owned record, with no self-references or borrowed XML. Native selected payloads retain their actual ModeledValue-to-typed-slot join, not a borrowed CT_Sdt. FieldQualifiedControls owns the successful actual G coverage decisions. Ordinary P snapshots own observations without this decision. Each source site owns its checked address, original selected token/path proof, partition membership and the four immutable comparison pieces. The enclosing immutable partition owns the rebased legacy ranges, strict remainder and modeled coverage. SourceSnapshots.fields becomes HashMap<usize, Arc<FieldSourceMetadata>>. FieldCloneBinding.facts becomes Option<Arc<FieldSourceMetadata>>. No result borrows source bytes or a frame.

FieldMetadataProjection owns an actual FieldMetadataOrigin descriptor, a single sparse selected control/piece token arena, sparse view/edit transforms, an optional current-view handle and a pending-correlation flag. It owns no XML and borrows no frame. Original physical paths/ranges and real scopes are retained once in the token arena. Each produced view refers to a prior view and actual edits or selected span, rather than cloning the token arena or owner text. The descriptor uses the actual captured Field occurrence and display association. It stores role/story/path/slot/result route/part proof. Its construction copies only those bounded owned facts from the already captured occurrence, then ends every snapshot borrow before the mutable producer calls. The complete ownership and call sequence is specified in the Q1361 section below.

The concrete private signatures are proposed as follows:

```rust
fn source_child_observed(
    parent: &str, span: Range<usize>,
    projection: Option<(&mut FieldMetadataProjection, usize)>,
) -> Result<(String, Option<usize>)>;

fn field_source_metadata(
    view: &str, complex: bool,
    projection: Option<FieldMetadataProjection>,
) -> Result<FieldSourceMetadata>;

fn source_without_text_properties(
    xml: &str, inherited: &NamespaceBindings,
    projection: Option<&mut FieldMetadataProjection>,
) -> Result<String>;

fn source_without_run_root_attributes(
    xml: &str, projection: Option<&mut FieldMetadataProjection>,
) -> Result<String>;

impl SourceMetadata {
fn body(
    content: &BodyContent, source: &SourceSnapshots,
    options: &ComparisonOptions,
    qualified: Option<&FieldQualifiedControls>,
) -> Result<Self>;
}
```

FieldControlModelCoverage is the private owned G-only typed coverage accumulator described above. The additional concrete signatures are:

```rust
fn graph_paragraph(
    &mut self, paragraph: &CT_P, graphs: &mut Vec<(String, String)>,
    nested_fields: bool, coverage: Option<&mut FieldControlModelCoverage>,
) -> Result<()>;
fn graph_links(
    &self, paragraph: &CT_P, graphs: &mut Vec<(String, String)>,
    coverage: Option<&mut FieldControlModelCoverage>,
);
fn graph_control_links(
    &self, control: &CT_Sdt, graphs: &mut Vec<(String, String)>,
    coverage: Option<&mut FieldControlModelCoverage>,
);
```

These are interface declarations, with substantive bodies to be implemented after approval. The six existing SourceMetadata run/paragraph/table/row/cell/control methods forward the same optional decision borrow as a final operand. They do not store it in returned state. paragraph_contains_fields passes None into its actual standalone paragraph walk. The other three body call sites are enumerated below. The two field metadata production sites own their actual optional sidecar, reborrow it with as_mut() for each source_without helper, then move it into field_source_metadata. That function owns a mutable local Option and reborrows it separately for the two reached child extraction sites. No shared-reference-to-mutable conversion or interior mutability is selected. The existing test helper passes None to the new field metadata projection operand and observes the exact legacy vector. source_without_text_properties has exactly two production call sites13305/13845 and one existing test47274, which pass Some/Some/None respectively. source_without_run_root_attributes has exactly one call13310 and forwards the same actual projection. The existing source_child interface and all its test bytes stay unchanged as explained above. There is no new callback, lifetime-owning context framework or argument-count overflow.

FieldQualifiedControls is the owned current guard decision index keyed by actual live Field lookup key. Its bindings contain the already qualified structural domain, source-site address and display site handles. Live keys are used only while the original model/snapshots are alive. FieldMetadataGuardSite, stored in the GuardFieldObservation sidecar, owns address/domain, actual cursor/width, field-control record index and comparison-piece facts. It does not keep a model pointer. SourceMetadata returns an owned map of these sites alongside its existing field_records map.

A selected four-piece opening/subtree is unchanged by the existing run-property and run-identity projections. Record its original node/path and source range during those existing reads. For metadata projection, carry sparse path-prefix/child-ordinal edits at the actual removed property/direct-Run boundaries. Join lower observed paths by these actual transformations. Namespace closure changes root plumbing, not descendant element ancestry. For eligible descendant control pieces, compare the observed selected bytes against the already selected original piece after the path proof. This is verification of a selected node, never selection by matching XML. Preserve the original field-relative address when views remove an envelope or a preceding Run. Build rebases with a single advancing cursor over the already ordered edits/sites, not a rescan or one full edit walk per site.

No all-byte map is built. Retain only selected control/piece paths, required edit boundaries and the active depth stack. Total owned path entries H are measured, not presumed equal to the control count. Any namespace-only root rewrite uses the producer's actual input span/output framing and declared path transform. A transform that cannot prove selected ancestry/bytes is not repaired by a lexical QName search. The old unsupported legacy route remains unqualified.

Keep new observation/index failures local and pending until the same creator's old source Result has completed. Do not let an added path/index check preempt the old namespace/attribute/residual error. In field_source_metadata, old Run reads still precede shell read even though final vector order is shell-first. A failed old read is returned unchanged, with no partially installed observation. An otherwise successful but contradictory admitted source-site record reaches the owning correlation failure. This is not a new sticky Source/Body budget or a way to continue as success after missing proof.

## Fact partition within the existing protected carrier

Use the EXISTING GuardItem.content_metadata BTreeMap carrier with two field-owned record kinds. The old "field" kind holds the protected NONPAYLOAD core. The narrowly new private kind "field-control" holds each selected qualified four-piece control payload. This is factorization of the existing Field record, not deletion of its protection or an independent replacement guard. GuardItem::eq remains unchanged and compares the entire same content_metadata map.

A guard with display=None, unsupported source, missing proof or an unproved partition keeps the exact whole legacy "field" record and creates no "field-control" record. For a genuinely qualified Field, SourceMetadata::run replaces each complete proved partition's exact legacy ranges with its strict core remainder and emits EVERY selected payload under "field-control" at the SAME actual Field cursor/width. It validates the modeled-node coverage against the same actual guard source walk before installing that partition. This includes the entire old opaque-control fact only through the complete three-way coverage proof above, never by deletion. Each payload record encodes the structural control domain and all four piece presence/event-order/canonical-facts, including FULL old contexts for every opaque fact. Source form/declaration proof is validated separately, and only protected forms occur in canonical facts. No tag/id/value selects the record. Old ordinary/non-Field SourceMetadata consumers continue to use legacy facts.

This specific split is necessary to avoid borrowing Field conversion authority. The existing encoding mapper at8600 replaces a "field" record wholesale after separate encoding/source proof. It must NOT be used to replace a formatting/control payload. Keeping payload cells under their own field-owned kind means the old encoding mapper remains unchanged and cannot overwrite them. It maps only the remaining core. The new payload records continue to participate in ordinary equality and receipt validation. No actual candidate fact is used to choose or manufacture an expected source policy.

SourceMetadata gains an owned per-Field site map. Each entry records its actual field cursor/width, "field-control" record index, structural control domain, actual FieldPolicyAddress and the four source-bound comparison pieces. GuardFieldObservation gains the matching owned site handles beside, not inside, its existing metadata_record tuple. The old tuple remains the core encoding/cursor record. Nested control sites are recorded against the actual enclosing root Field metadata record even when a descendant Field has no separate core entry. The nearest input Field address remains explicit in each site.

SourceMetadata::body gains an optional qualified-site input. Only guard_source_body_at supplies the actual qualified GuardProjection field/site decisions from state.field_keys and state.fields. Its other two actual calls, compare_body_impl14418 and the projected-host facts collector32060, pass None and retain exact legacy behavior. Nested GuardHost bodies use their own actual guard call and source inventory. No default SourceSnapshots or map can make a legacy caller qualified.

The current simple-field Run/shell combination preserves its old fact ordering and current Result order. A control's source path and final fact record index are different units. The former supplies input ownership, the latter locates the expected comparison copy. Both must be checked. Absent pieces still have an explicit qualified cell. Extra same-local metadata occurrences and all unrelated facts remain in the core and cannot be swept into the first selected payload.

## Atomic expected-only dual consumer

Extend reconcile_field_expected_policy's staged plan to validate and update BOTH the display payload site and "field-control" site. Apply only for a committed revision2 ControlPayload receipt after actual successful original-root publication. Run receipts remain property-only. Rejection/direct guards receive no reconciliation. Ignored stories/Fields create no receipts or policy sites.

For each receipt, resolve the edited role1 pool owner against expected guard role0 through the existing actual source association and structural domain. Require one logical metadata payload site, exact field cursor/width, valid record index, four complete pieces, current scope/dependency facts and actual matching edited source proof. All display representations of the same logical control, including an outer and a descendant Field display, must agree. They are representations of one site, not duplicate receipts. Conversely repeated receipt use, overlapping ownership, a second metadata target, missing piece, stale index or cross-control association is the owning correlation failure. Do not deduplicate or repair it.

Validate the existing edited fact record against its captured edited payload before staging. Use only the original input pool's captured four pieces for replacement. Preserve all expected text/content, graph, form/instruction, property/model state, nonpayload core and other metadata records. Stage each affected display/metadata record once, counting actual copied bytes. Validate all sites and intervals before installing any change. A failure leaves the original entire expected package unmodified and returns the existing exact Error::Other("comparison cannot correlate expected Field source policy"). No actual candidate package is modified by this consumer.

Keep the current conversion validation call order before policy reconciliation. This amendment does not waive an actual earlier conversion, source-budget, graph or QName error, does not change conversion witnesses, and does not count one as support GREEN. The separate field-control kind prevents whole-core encoding mapping from erasing payload protection. Add an unchanged-control form-conversion counterpart and an old nested source-budget competitor. If the latter's actual old source/semantic check fails before reconciliation, preserve its exact result and unvisited policy tail. Do not reroute the check to make a new combination green. Every original mandatory positive remains required under its approved actual source domain.

## Transaction, clones and transfer

Observation records are immutable owned source data. Snapshot copies and prepared/clone bindings carry the Arc record together with the exact occurrence and namespace association. Save/install/reverse-restore/remove it on every existing normal/error path, including partial binds. Do not look up a later clone address to recover an origin. Existing live pointer keys remain frame-local lookups only.

Original owner-pool and receipt transactions retain their revision2 marks. Control payloads are interned once per complete checked input role/address/association and are not reparsed per fragment. Nested Metadata transfer appends/remaps pool indices once. The payload/source-site addresses do not rebase with publication leaf offsets. Expected guard fact indices are resolved later from that guard's actual owned source records, never transported as indices from an earlier Metadata frame.

Paragraph/control/paired/no-op/host failures roll back the same receipt and pool suffixes already required by revision2. Tentative output creates no metadata receipt. A projected no-op keeps only actual retained-source policy. Failed expected correlation installs no display OR metadata changes. Actual receiver/package publication remains under the existing final candidate commit. Earlier arbitrary callback/private partial effects retain their current contract, with no fabricated general rollback.

## Error and work contracts

The lower legacy read/attribute/decode/residual Result is completed in its old order. Optional source observation does not move a new namespace/value validation ahead of it. Unknown/unbound values that were opaque stay recorded opaque. No added schema/model parser, checked Field getter, SourceSnapshot::body capture, Field factory, map allowance or checked-work budget is introduced. The new helper substitutes for the old reader call at the same site. Namespace origin tracking and semantic payload facts are derived from the existing event/tree data.

The new lower bridge's ordinary Result is EXACTLY the reached old parser/decoder Result. Observation-only contradictions do not add an early public parser Err. Preserve their unqualified partition state in the owned result. In Native, a missing unsupported site stays strict legacy. A contradictory required receipt/projection is retained as a pending owned correlation disposition, without installing a partition or returning during a newly reached metadata capture. Complete the existing source/guard/conversion reads in their original order first, including a later competing malformed source on another field. Only at the existing post-validation expected-policy seam may a required pending correlation disposition become the exact owning Other error. A direct no-receipt guard remains an unequal/strict legacy observation, not a new source constructor refusal. This is a local receipt-validation disposition, not a new sticky parser/resource channel or allowance.

A Native observer/projection/site contradiction is checked only after the reached old source Result. It cannot mask that old Err. No Err is swallowed or classified by text. Existing caught optional source behavior is unchanged. An admitted supported ordinary case must not gain a new refusal merely because several owners or intervals exist. Genuine malformed original input and unsupported legacy geometry retain their old cause/fallback. A private corrupted-site sensitivity exercises only the new correlation boundary.

For E actual reader events, F legacy fact bytes, C selected controls, P total selected metadata/opening bytes, N actual captured namespace bytes, H actual owned path entries, K actual partition-core bytes and D active depth, retain O(E+F+P+N+H+C+D+K) work/storage for this amendment. H is not treated as free or claimed to be C. A selected physical owner path is retained once, never once per scalar fragment. The existing residual emitter already traverses/owns source paths and full node scopes. Additional path/context observation must be bounded by those actual reached paths/scopes and independently measured, with no new allowance. Existing overlapping Field windows are charged as overlapping actual inputs. No full story/owner rescan is added. Existing source_without* and source_child readers perform the same number of invocations. The extra source-path and edit mapping is measured at those existing primitive sites. No property/control source subtree is interpreted once per scalar fragment. No complete Field/control text clone is added for metadata bookkeeping. Actual alternate core bytes K and modeled-node path entries are charged, including overlapping actual source windows. The extra emit visits are independently counted and bounded by the parsed nodes/events reached for each maximal partition, not one traversal per nested control or scalar fragment.

Observe actual lower read_events/nodes/emit_visits and actual owned payload/path/namespace/fact copies. Native counters aggregate the returned physical work once per actual old call. G and P remain TWO real acquisitions. Their new metadata acquisition metrics are asserted as independently captured G plus P, alongside the unchanged original15 metric labels. A simple zero-Field paragraph still has two old captures/censuses and zero Field metadata observer calls/sites. The unchanged pure complex one-Field fixture's preprocessed residual input has five Runs, three Empty field markers, instrText and t under one paragraph. The lower residual wrapper gives24 read calls including EOF and12 nodes. These are source-derived prospective counts per old metadata call, not measured runtime. Both G and P have one such call per Field. Selected in-Field control sites remain0 on that fixture. Nested source-window/work expectations use independent actual G/P baselines, not a guard's observed failure.

## Exact implementation and acceptance closure

CALLERS.json is the finite proposed migration table. LITERALS.json freezes the complete original/edited/source-policy baselines, corrected exact old direct pair and independent true positives/strict controls. All tests are prospective. Preserve Q1335's exact accepted diff, full Q1329, Q1336 independent G/P candidate, original seven/44/Q195/Q1305/N194, all A1-A12 and full old/new control obligations. Existing failed/passing/runtime/diagnostic evidence remains attributed to its old source. No new RED/GREEN is claimed.

Add one lower test in properties.rs::tests, proposed selector properties::tests::f387_field_control_sites_keep_legacy_and_opaque_facts. It compares new observation.facts against the OLD public helper for every row, verifies exact source paths/ranges/presence/owned fact partitions and actual counters, and checks that unrelated facts remain in the core. It does not use expected strings derived from candidate output. Extend the existing Native controls for sdt_entry/content_entry/direct alias, complete pending/save/reopen/A-R/Q195, strict unknown/QName/nonpayload/error controls and source-bound sensitivities. No new test binary/module is needed.

Future lower supported configuration is pinned cargo test -p rdocx-oxml --all-features --lib --no-run with --locked --offline --jobs2, stack8388608, actual Cargo JSON artifact selection, copied executable and exact positive catalogue before the one new body. Existing Native all-features lib and original selected lower/Native/integration/Python/CLI contracts stay required as Root grants. Changed-crate scoped strict Clippy now includes rdocx-oxml and rdocx. No build/target or runtime action is authorized by this proposal. Sensitivities require exact restoration and affected GREEN before gate credit.

HLD impact remains the existing five-file list. 03 describes field core plus control-payload fact partition and the narrow pure lower bridge. 04 describes source-site projection, real original namespace meanings and exact original physical preservation. 10 distinguishes unchanged Native/Python/CLI signatures from the additive Rust lower observation API and explicit alias/opaque boundaries. 12 adds dual-carrier controls, lower legacy-output differential, source work and failed atomic correlation. 14 describes the adopted bounded support once implemented, without premature completion. Public API/SemVer/installed/WASM/compiler, independent microscope/scoped, final native/Word/schema/hash49/RSS/full and every inherited provider/final rider remain due.

## Risk routing additions and compatibility

This amendment additionally matches parser/serializer, published Rust API, raw XML input, cached projection, shared semantic consumers and performance routing. Read docs/hld/04-opc-and-packaging.md, 06-presentationml-model.md, 10-bindings-spec.md and the existing design/differential-testing references. It adds no physical writer, XML placement, package format, numeric policy or binding method. The old raw API remains tokenization plus its current namespace/value/error policy, not a new schema/well-formedness promise. Supported opaque/unbound inputs remain preserved. The new helper is a minor additive Rust API surface in a published crate, even though doc-hidden. It is not stable fact-string serialization. Root must explicitly adopt this material API scope and preserve the published-crate dry-run/package-size rider, installed/import/API checks and compiler/WASM compatibility at the final integrated gate. No per-worker publication is authorized.

The deterministic local controls include zero/one/nested/many partitions, supported/legacy owner contexts, independent G/P acquisition, each selected metadata piece plus strict remainder, held captured record/clone/fresh guard/save-reopen concordance and old malformed first-error competitors. Typed/refreshed model/source mutation captures a NEW immutable snapshot record. No accessor mutates an already held observation, and no stale frame record is shared into a changed model without the existing explicit clone binding. Source replacements and prepared/clone field frames are the only addressed writers and are enumerated in CALLERS.json. Every inherited native/Python/CLI, Word/schema/hash49, RSS and final full-acceptance rider stays due. No baseline is re-recorded.

Q1350 and Q1357 remain separately registered findings under the same F387 feature. No existing public signature changes, old generic caller migration, physical writer delta, baseline rerecord, new product file/module or approval is implied. The new additive doc-hidden Rust function and concrete data types are the one explicit public API exception requiring review/adoption. Canonical remains unchanged by this packet. END proposed amendment.


# Q1361 sparse mutable projection ownership correction

NONAUTHORITATIVE successor contract. This section replaces only the inconsistent XML/projection ownership chain in the preceding complete amendment. All lower API, maximal partition, strict remainder, four-piece policy, actual model coverage, original-biased dual-consumer reconciliation and inherited acceptance remain operative. No implementation or independent approval is claimed.

## Selected owners and fields

The existing returned String owns every produced XML buffer exactly once. FieldMetadataProjection is a separate owned sparse sidecar. It contains no full XML buffer, borrowed XML slice, CT_Sdt, complete Field/control-text clone, Rc/RefCell, lock or raw pointer. Scalar view/token handles index owned vectors and are never used as model identity. Keep the existing concrete FieldMetadataOrigin and field-control source-site/partition records from the preceding amendment. Their actual owner/role/story/path/slot/occurrence/publication meanings are unchanged.

The following private record envelope closes the mutable storage and handle units. The token payload below is the preceding amendment's selected physical path, selected opening/form/declaration and real-scope proof, retained once. It does not retain control content XML. The existing lower observation remains the owner of emitted payload/strict-core comparison facts. Native moves those facts into the one final metadata record rather than cloning a complete qualified Field vector.

```rust
struct FieldMetadataProjection {
    origin: FieldMetadataOrigin,
    tokens: Vec<FieldMetadataTokenProjection>,
    views: Vec<FieldMetadataView>,
    current_view: Option<usize>,
    pending_correlation: bool,
}
struct FieldMetadataTokenProjection {
    control_slot: usize,
    piece_slot: Option<usize>,
    original_path: Vec<usize>,
    original_span: Range<usize>,
    original_opening: Range<usize>,
    real_scope: NamespaceBindings,
    ordered_attributes: Vec<(String, String)>,
    declarations: NamespaceBindings,
    empty_form: bool,
}
struct FieldMetadataView {
    produced_len: usize,
    transform: FieldMetadataTransform,
}
enum FieldMetadataTransform {
    Input,
    Edits { parent: usize, edits: Vec<FieldMetadataEdit> },
    Child {
        parent: usize, selected: Range<usize>,
        selected_path: Vec<usize>, opening_growth: usize,
    },
    Splice {
        parent: usize, replaced: Range<usize>,
        replaced_path: Vec<usize>, replacement: usize,
    },
}
struct FieldMetadataEdit {
    source: Range<usize>,
    produced_len: usize,
    parent_path: Vec<usize>,
    removed_children: Range<usize>,
    produced_children: usize,
}
```

All paths are physical element ordinals, not a metadata value or the lower emitter's relative fact path. control_slot/piece_slot are local source-observation slots in the current Field, not tag/id equality keys or a global control index. The four piece slots have the preceding amendment's fixed ordering. Source and produced byte coordinates are separate from typed scalar intervals and output-leaf cursor coordinates. NamespaceBindings and attribute values are bounded owned namespace/opening facts charged at their real copies, not a hidden XML buffer. Declaration origin is determined by the existing producer plus origin/path proof: real source declarations remain source-owned, and the known generated wrapper/closure edits remain producer-owned. No decision is inferred from a binding's spelling, URI or equality to w.

The Input view is the exact initial preprocessing argument. origin retains its already selected real payload range and generated shell relationship, so Input is not an assertion that all wrapper bytes came from Source. A helper may append zero or more transforms during its existing production and set current_view only after its old successful return value is available. In particular source_without_text_properties records its existing source_fragment closure as a Child over the whole input range, then its property/identity Edits. source_without_run_root_attributes records actual emitted root-opening Edits during its existing loop. Empty replacements have produced_len0. Each edit retains its actual parent physical path and element-child ordinal interval, observed in the same existing event/depth walk. removed_children is an empty interval and produced_children0 for an opening-only rewrite. A removed property or direct Run has its real child interval and produced_children0. Splice and Child record the actual selected physical path while the old scanner runs, not a later path search. The shell splice keeps its selected fldSimple root and applies the recorded descendant removals. Generated framing has a separately known path relationship in origin. These path facts are copied and charged as H, not reconstructed by a new XML reader. A Child's opening_growth comes from that actual namespace-closure output, not a new parser. The untouched descendant suffix and generated opening distinction are those already proved by the namespace producer and selected token/edit record. Necessary source-local declarations are never stripped from the real-scope proof.

No view duplicates the token arena. Edits store ranges/lengths, not replacement text. For each selected site the join resolves its actual transform chain and checked path-prefix/ordinal edits. Each chain has the fixed helper/extraction/splice depth of this call sequence. Distribute the already ordered selected sites among direct-Run intervals with advancing cursors and retained enclosing-node stack. Do not walk every Run for every site, scan all previous views, clone all tokens for each Run or construct a byte map. A nested control retains its distinct original path/piece slots inside its one maximal partition. Any missing required handle, overflow, disagreement or ambiguous selected ancestry sets pending_correlation, not a new earlier Result.

FieldSourceMetadata's complete fields are the preceding legacy vector, controls and maximal partitions plus projection: Option<FieldMetadataProjection>. The latter is moved once at final return and thereafter immutable under Arc. A source site stores local token/view handles and its owned comparison pieces/checked source address. These handles refer only to vectors owned by the same final record, with no Rust self-reference. A clone/binding copies the enclosing Arc, not its XML, paths or token arena. Origin and site addresses remain original-source facts under the existing association rules.

## Exact signatures and compatibility

```rust
fn source_child(parent: &str, span: Range<usize>) -> Result<String>;
fn source_child_observed(
    parent: &str, span: Range<usize>,
    projection: Option<(&mut FieldMetadataProjection, usize)>,
) -> Result<(String, Option<usize>)>;
fn source_without_text_properties(
    xml: &str, inherited: &NamespaceBindings,
    projection: Option<&mut FieldMetadataProjection>,
) -> Result<String>;
fn source_without_run_root_attributes(
    xml: &str, projection: Option<&mut FieldMetadataProjection>,
) -> Result<String>;
fn field_source_metadata(
    view: &str, complex: bool,
    projection: Option<FieldMetadataProjection>,
) -> Result<FieldSourceMetadata>;
```

source_child keeps the exact old signature and calls source_child_observed(parent, span, None).map(|(xml, _)| xml). Move the existing scanner body into the observed core. This is the selected substantive core with actual metadata and compatibility consumers, not a second scanner or a new forwarding layer elsewhere. The original scanner's wrapped allocation, resolver iteration, source_fragment call and ordinary Result order stay exact. On success with None it returns (old_xml, None). On success with Some((p, parent_view)) it appends the bounded Child transform and returns (old_xml, Some(child_view)) when proof is complete. On new proof failure it returns the same old XML with None, marking p pending. No observer error preempts the old scanner/namespace/source_fragment error. The returned tuple borrows neither parent nor p. This explicit parent handle does not depend on a mutable current-view cursor shared between sibling extractions.

The two preprocessing helpers keep String returns, reborrow the sidecar for only their call, record actual already executed event/edit information, and end that borrow on return. They never hand ownership of XML to p. A creator owns its optional p, then moves it into field_source_metadata. That function declares a mutable local projection and supplies successive exclusive borrows with projection.as_mut(). No shared reference is converted to mutable, no lifetime parameter is added and no helper stores a borrow beyond its call.

## Two actual creators and transfer

At comparison.rs13305-13315, preserve the existing real detached/source_replacement/fallback raw selection, UTF8 validation, actual root bindings, field_scopes insertion and generated opening/closing. After capture_field_occurrence has succeeded, construct an owned optional projection from that exact captured occurrence and display association. End that snapshot borrow before preprocessing. Missing ordinary geometry stays the old strict unqualified route. New proof inconsistencies are pending only. Preserve the old generated format String allocation and its payload range. Invoke source_without_text_properties on that same argument with projection.as_mut(). Its returned String is view. If shared_fields contains the actual live Field key, invoke source_without_run_root_attributes(&view, projection.as_mut()) and move its returned String into the replacement view. Otherwise move view unchanged. Finally call field_source_metadata(&view, field.is_complex(), projection), moving p, and insert Arc::new(facts) at the same successful insertion seam. The String view remains a local borrower input only until that call returns, then drops. No completed record borrows it.

At comparison.rs13844-13851, hoist the existing nested expression without changing its evaluation order. First execute field_result_source_paragraph(&source, &scope)? into an owned local input. This is the existing XML-producing call, not a new one. Construct the optional owned sparse projection from the already successful capture_field_occurrence and actual content owner/range/closure proof. Its initial view is that exact input, including its generated paragraph relationship. Execute source_without_text_properties(&input, &Vec::new(), projection.as_mut())? into local view. Then move projection into field_source_metadata(&view, field.is_complex(), projection)?. Only after success insert Arc::new(facts) under the existing Field key. No mutable borrow of self.fields encloses projection construction or the helper calls. The existing field_scopes insertion and its scope.clone occur in their old order. Neither input nor view is cloned into the sidecar.

The existing test at47273 passes None to both new optional operands and checks facts.legacy against its unchanged exact expected vector. The sole source_without_run_root_attributes caller is13310. source_without_text_properties has exactly the two production callers above and this one test. The only two source_child migrations are9056 and9060 inside field_source_metadata. All68 existing textual source_child call sites retain their two operands and all old test bytes. No new field extraction call or reader is added.

## Simple extraction, ownership and first errors

Inside field_source_metadata, own mutable projection and save main_view = projection.as_ref().and_then(|p| p.current_view). Preserve remainder = view.to_owned() as the EXISTING allocation. Preserve direct_word_element_spans(view, "fldSimple") and its exact uniqueness error first. Build the optional observer argument with projection.as_mut().zip(main_view). This expression is Option<(&mut FieldMetadataProjection, usize)> and cannot manufacture a parent handle. Call the observed core at old9056 to obtain (field_xml, field_view). The field_xml String is the sole owner of that closed child. No p borrow remains after return.

Preserve direct_word_element_spans(&field_xml, "r") and the existing direct-Run ordering. At old9060, for each actual span call source_child_observed(&field_xml, span.clone(), projection.as_mut().zip(field_view)). Every Run deliberately uses the same field_view scalar, not the previous Run view. The owned (actual, run_view) tuple survives only for this iteration. Replace old9061 with exactly one new lower observed bridge on actual.as_bytes(). Bind its owned observation against run_view and the original sparse token record while actual is alive. Move its exact legacy vector into the existing Run-fact staging vector. Move selected payload/core observations and local fact spans into bounded staging records, without cloning the vector or retaining actual. Then drop actual. Any lower ordinary error returns immediately exactly where the old call did, before a later Run or shell read.

After every direct Run succeeds, move field_xml into shell exactly as today. Remove the actual saved direct-Run spans in reverse order, preserving old XML operations. Record one Edits view of field_view for these removals. This appends shell_view without altering field_view or prior run_view descriptors. Preserve remainder.replace_range(simple_span, &shell), including its existing copy of shell bytes. Record a Splice view of main_view at that actual simple_span with shell_view as replacement. The remainder String remains the sole XML owner for the shell residual input. No XML is retained in either transform.

Only now replace old9072 with its one observed lower call over remainder.as_bytes(). Join its observation through remainder_view. Old shell parsing therefore still follows all old Run calls. Its legacy fact vector comes FIRST in the final record. Save its length, move the staged Run facts after it in original Run order, and rebase Run observation ranges with checked shell length plus preceding Run fact lengths. Lengths are actual Vec lengths, not XML lengths or output-leaf offsets. The old vector is moved with append/extend, never cloned for indexing. Each staged site is moved once into its final partition/site record. A failed checked rebase becomes pending correlation only after all old reads have succeeded. No receipt is constructed by a fact-index coincidence.

For complex form, replace old9076 with exactly one observed lower call on view.as_bytes(), join through main_view and move its legacy/partition/site data into the final record. There is no simple extraction, remainder clone, direct-Run loop or shell view on this branch. Test None returns the exact old facts with no eligible sites. For either form, move the now completed optional projection into FieldSourceMetadata at return. The caller's view is never returned or borrowed by that record.

A contradictory record does not enable a partition. Missing unsupported occurrence/empty geometry is the unchanged strict legacy route. For an admitted required policy join, pending correlation is reported only at the existing owning correlation disposition after the creator's entire old source Result and all earlier guard/conversion errors complete. Direct/rejection no-receipt routes keep strict complete legacy facts and gain no new source-constructor refusal. If any old call fails, drop every local p, String and observation staging value and return that exact old error. No partial FieldSourceMetadata is inserted. Existing earlier field_scopes/occurrence writes retain their old behavior and are not represented as a new transaction rollback.

## Final consumers, copies and restoration

SourceSnapshots.fields12139 owns Arc<FieldSourceMetadata>. Prepared bind12840 copies the complete Arc only after the existing actual child association is proved. FieldCloneBinding.facts13914/13941 saves the whole Option<Arc<_>>. Installation carries the same immutable source proof with its already checked association, and reverse restore14082 restores exact prior Some/None and pointer value on every existing exit. No view handle is ever rebased to clone address or candidate text. The six SourceMetadata recursive routes, G decision borrow, field_source_facts14142 and both display/independent metadata consumers remain precisely the preceding amendment. field_source_facts returns only the exact legacy vector. Copy-out to comparison-piece/guard facts is at the preceding substantive consumer sites, with all copied strings/paths/scopes/expected staged facts measured. Projection ownership itself grants no qualified G decision or P publication receipt.

Existing source_child wrapped-parent allocations, source_fragment output, preprocessing closed/output Strings, remainder clone, shell move and shell-to-remainder copy retain their actual old accounting. Additional owned origin/path/namespace/attribute copies, sparse descriptors, staging entries and lower alternate emit work are charged at their actual sites. No additional XML buffer clone is permitted. Zero observer None performs no sidecar allocation. Each Some input owns one token arena and origin descriptor. Each Run adds only its actual Child descriptor and moved observation, not another arena or Field XML. Checked work, real G and P producers, actual getter counts and full prior limits remain unchanged. No counter is a constant justified by a failure, and no Source/output credit or quota is added.

## Affected controls and remaining gate

LITERALS.json retains all27 complete rows byte-exact. COMMANDS.json and the legacy caller census are byte-exact. Do not rename selectors, replace independent baselines, weaken strict negatives, alter the Q1329 block, relabel an epoch or claim a runtime pass. All inherited tests remain required without new selectors, fixtures or control assertions in this ownership-only revision. The ownership correction changes only the callable producer/sidecar chain and its exact fields/signatures.

A different affected reviewer must assess this complete effective contract and actual callsites before Root adoption and implementation. No self-review result is provided. All prior full mechanism, A1-A12, original7/44/Q195/Q1305/N194, complete Q1329, Q1335/Q1336, old b98 public17 passing epoch, failed fcc epoch, both diagnostic epochs, API/HLD/scoped/microscope/Word/native/schema/hash49/RSS/installed/final debt remain. END ownership correction.


## Finite embedded LITERALS.json

```json
{
  "authority": "prospective source-shaped literal discriminators, UNCOMPILED/UNRUN",
  "inherited_public_rows_exact": true,
  "changed_direct_classification_only": "exact retained_old_direct_alias_pair is strict negative by INT source-preservation disposition",
  "rows": {
    "sdt_entry": {
      "original": "<w:p xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:x=\"urn:f387:opaque\"><w:fldSimple w:instr=\" PAGE \"><w:sdt x:note=\"root-original\"><w:sdtPr><w:tag w:val=\"fixed\"/></w:sdtPr><w:sdtContent x:note=\"fixed\"><w:r><w:rPr><w:b/></w:rPr><w:t>A</w:t></w:r></w:sdtContent></w:sdt></w:fldSimple></w:p>",
      "edited": "<w:p xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:x=\"urn:f387:opaque\"><w:fldSimple w:instr=\" PAGE \"><w:sdt x:note=\"root-edited\"><w:sdtPr><w:tag w:val=\"fixed\"/></w:sdtPr><w:sdtContent x:note=\"fixed\"><w:r><w:rPr><w:b/></w:rPr><w:t>A</w:t></w:r></w:sdtContent></w:sdt></w:fldSimple></w:p>",
      "accept_baseline": "<w:p xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:x=\"urn:f387:opaque\"><w:fldSimple w:instr=\" PAGE \"><w:sdt x:note=\"root-original\"><w:sdtPr><w:tag w:val=\"fixed\"/></w:sdtPr><w:sdtContent x:note=\"fixed\"><w:r><w:rPr><w:b/></w:rPr><w:t>A</w:t></w:r></w:sdtContent></w:sdt></w:fldSimple></w:p>",
      "reject_baseline": "<w:p xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:x=\"urn:f387:opaque\"><w:fldSimple w:instr=\" PAGE \"><w:sdt x:note=\"root-original\"><w:sdtPr><w:tag w:val=\"fixed\"/></w:sdtPr><w:sdtContent x:note=\"fixed\"><w:r><w:rPr><w:b/></w:rPr><w:t>A</w:t></w:r></w:sdtContent></w:sdt></w:fldSimple></w:p>",
      "configurations": [
        "Run",
        "Word",
        "Character"
      ],
      "direct_guards": "unequal without receipts",
      "public_policy": "both destinations retain actual original openings"
    },
    "content_entry": {
      "original": "<w:p xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:x=\"urn:f387:opaque\"><w:fldSimple w:instr=\" PAGE \"><w:sdt x:note=\"fixed\"><w:sdtPr><w:tag w:val=\"fixed\"/></w:sdtPr><w:sdtContent x:note=\"content-original\"><w:r><w:rPr><w:b/></w:rPr><w:t>A</w:t></w:r></w:sdtContent></w:sdt></w:fldSimple></w:p>",
      "edited": "<w:p xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:x=\"urn:f387:opaque\"><w:fldSimple w:instr=\" PAGE \"><w:sdt x:note=\"fixed\"><w:sdtPr><w:tag w:val=\"fixed\"/></w:sdtPr><w:sdtContent x:note=\"content-edited\"><w:r><w:rPr><w:b/></w:rPr><w:t>A</w:t></w:r></w:sdtContent></w:sdt></w:fldSimple></w:p>",
      "accept_baseline": "<w:p xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:x=\"urn:f387:opaque\"><w:fldSimple w:instr=\" PAGE \"><w:sdt x:note=\"fixed\"><w:sdtPr><w:tag w:val=\"fixed\"/></w:sdtPr><w:sdtContent x:note=\"content-original\"><w:r><w:rPr><w:b/></w:rPr><w:t>A</w:t></w:r></w:sdtContent></w:sdt></w:fldSimple></w:p>",
      "reject_baseline": "<w:p xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:x=\"urn:f387:opaque\"><w:fldSimple w:instr=\" PAGE \"><w:sdt x:note=\"fixed\"><w:sdtPr><w:tag w:val=\"fixed\"/></w:sdtPr><w:sdtContent x:note=\"content-original\"><w:r><w:rPr><w:b/></w:rPr><w:t>A</w:t></w:r></w:sdtContent></w:sdt></w:fldSimple></w:p>",
      "configurations": [
        "Run",
        "Word",
        "Character"
      ],
      "direct_guards": "unequal without receipts",
      "public_policy": "both destinations retain actual original openings"
    },
    "nonempty_alias_control": {
      "original": "<w:p xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:x=\"urn:f387:opaque\"><w:fldSimple w:instr=\" PAGE \"><w:sdt x:note=\"root-original\"><w:sdtPr><w:tag w:val=\"fixed\"/></w:sdtPr><w:sdtContent x:note=\"content-original\"><w:r><w:rPr><w:b/></w:rPr><w:t>A</w:t></w:r></w:sdtContent></w:sdt></w:fldSimple></w:p>",
      "edited": "<w:p xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:x=\"urn:f387:opaque\"><w:fldSimple w:instr=\" PAGE \"><q:sdt xmlns:q=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:w=\"urn:f387:foreign\" x:note=\"root-edited\"><q:sdtPr><q:tag q:val=\"fixed\"/></q:sdtPr><q:sdtContent x:note=\"content-edited\"><q:r><q:rPr><q:b/></q:rPr><q:t>A</q:t></q:r></q:sdtContent></q:sdt></w:fldSimple></w:p>",
      "accept_baseline": "<w:p xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:x=\"urn:f387:opaque\"><w:fldSimple w:instr=\" PAGE \"><w:sdt x:note=\"root-original\"><w:sdtPr><w:tag w:val=\"fixed\"/></w:sdtPr><w:sdtContent x:note=\"content-original\"><w:r><w:rPr><w:b/></w:rPr><w:t>A</w:t></w:r></w:sdtContent></w:sdt></w:fldSimple></w:p>",
      "reject_baseline": "<w:p xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:x=\"urn:f387:opaque\"><w:fldSimple w:instr=\" PAGE \"><w:sdt x:note=\"root-original\"><w:sdtPr><w:tag w:val=\"fixed\"/></w:sdtPr><w:sdtContent x:note=\"content-original\"><w:r><w:rPr><w:b/></w:rPr><w:t>A</w:t></w:r></w:sdtContent></w:sdt></w:fldSimple></w:p>",
      "configurations": [
        "Run",
        "Word",
        "Character"
      ],
      "additional_direct_alias_positive": "<w:p xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:x=\"urn:f387:opaque\"><w:fldSimple w:instr=\" PAGE \"><q:sdt xmlns:q=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:w=\"urn:f387:foreign\" x:note=\"root-original\"><q:sdtPr><q:tag q:val=\"fixed\"/></q:sdtPr><q:sdtContent x:note=\"content-original\"><q:r><q:rPr><q:b/></q:rPr><q:t>A</q:t></q:r></q:sdtContent></q:sdt></w:fldSimple></w:p>",
      "source_context": "q binds W on actual control, w locally foreign, original physical owner uses w=W"
    },
    "retained_old_direct_alias_pair": {
      "original": "<w:p xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:x=\"urn:f387:opaque\"><w:fldSimple w:instr=\" PAGE \"><w:sdt x:note=\"root-original\"><w:sdtPr><w:tag w:val=\"fixed\"/></w:sdtPr><w:sdtContent x:note=\"content-original\"><w:r><w:rPr><w:b/></w:rPr><w:t>A</w:t></w:r></w:sdtContent></w:sdt></w:fldSimple></w:p>",
      "edited": "<w:p xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:x=\"urn:f387:opaque\"><w:fldSimple w:instr=\" PAGE \"><q:sdt xmlns:q=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:w=\"urn:f387:foreign\" x:note=\"root-original\"><q:sdtPr><q:tag q:val=\"fixed\"/></q:sdtPr><q:sdtContent x:note=\"content-original\"><q:r><q:rPr><q:b/></q:rPr><q:t>A</q:t></q:r></q:sdtContent></q:sdt></w:fldSimple></w:p>",
      "direct_equal": false,
      "classification": "INT-selected correction, unchanged exact prior additional_direct_alias_positive input. Full opaque contexts differ. Never passed or deleted."
    },
    "known_only_shadow_alias_positive": {
      "original": "<w:p xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:x=\"urn:f387:opaque\"><w:fldSimple w:instr=\" PAGE \"><w:sdt><w:sdtPr><w:tag w:val=\"fixed\"/></w:sdtPr><w:sdtContent><w:r><w:rPr><w:b/></w:rPr><w:t>A</w:t></w:r></w:sdtContent></w:sdt></w:fldSimple></w:p>",
      "edited": "<w:p xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:x=\"urn:f387:opaque\"><w:fldSimple w:instr=\" PAGE \"><q:sdt xmlns:q=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:w=\"urn:f387:foreign\"><q:sdtPr><q:tag q:val=\"fixed\"/></q:sdtPr><q:sdtContent><q:r><q:rPr><q:b/></q:rPr><q:t>A</q:t></q:r></q:sdtContent></q:sdt></w:fldSimple></w:p>",
      "direct_equal": true,
      "premise": "Only known Word/tag/typed text facts, no foreign opaque opening values/subtrees. q=Word/w=foreign is actual local source context."
    },
    "opaque_alias_identical_complete_maps_positive": {
      "original": "<w:p xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:x=\"urn:f387:opaque\"><w:fldSimple w:instr=\" PAGE \"><q:sdt xmlns:q=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:w=\"urn:f387:foreign\" x:note=\"root-original\"><q:sdtPr><q:tag q:val=\"fixed\"/></q:sdtPr><q:sdtContent x:note=\"content-original\"><q:r><q:rPr><q:b/></q:rPr><q:t>A</q:t></q:r></q:sdtContent></q:sdt></w:fldSimple></w:p>",
      "edited": "<w:p xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:x=\"urn:f387:opaque\"><w:fldSimple w:instr=\" PAGE \"><r:sdt xmlns:q=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:w=\"urn:f387:foreign\" x:note=\"root-original\"><r:sdtPr><r:tag r:val=\"fixed\"/></r:sdtPr><r:sdtContent x:note=\"content-original\"><r:r><r:rPr><r:b/></r:rPr><r:t>A</r:t></r:r></r:sdtContent></r:sdt></w:fldSimple></w:p>",
      "direct_equal": true,
      "premise": {
        "actual_control_maps_both": {
          "q": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
          "r": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
          "w": "urn:f387:foreign",
          "x": "urn:f387:opaque"
        },
        "no_binding_deleted": true,
        "opaque_names_values_and_encoded_values_equal": true,
        "element_alias": "q to r, both actual Word",
        "actual_assertion": "Assert ENTIRE actual source namespace maps equal, then all four specified entries. Do not assert only a subset or discard inherited bindings."
      }
    },
    "opaque_qname_context_negative": {
      "original": "<w:p xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:x=\"urn:f387:opaque\"><w:fldSimple w:instr=\" PAGE \"><w:sdt x:type=\"w:Kind\"><w:sdtPr><w:tag w:val=\"fixed\"/></w:sdtPr><w:sdtContent x:note=\"content-original\"><w:r><w:rPr><w:b/></w:rPr><w:t>A</w:t></w:r></w:sdtContent></w:sdt></w:fldSimple></w:p>",
      "edited": "<w:p xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:x=\"urn:f387:opaque\"><w:fldSimple w:instr=\" PAGE \"><q:sdt xmlns:q=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:w=\"urn:f387:foreign\" x:type=\"w:Kind\"><q:sdtPr><q:tag q:val=\"fixed\"/></q:sdtPr><q:sdtContent x:note=\"content-original\"><q:r><q:rPr><q:b/></q:rPr><q:t>A</q:t></q:r></q:sdtContent></q:sdt></w:fldSimple></w:p>",
      "direct_equal": false,
      "premise": "No new x:type QName grammar. The old complete effective maps already differ."
    },
    "opaque_literal_change_negative": {
      "original": "<w:p xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:x=\"urn:f387:opaque\"><w:fldSimple w:instr=\" PAGE \"><w:sdt x:note=\"root-original\"><w:sdtPr><w:tag w:val=\"fixed\"/></w:sdtPr><w:sdtContent x:note=\"content-original\"><w:r><w:rPr><w:b/></w:rPr><w:t>A</w:t></w:r></w:sdtContent></w:sdt></w:fldSimple></w:p>",
      "edited": "<w:p xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:x=\"urn:f387:opaque\"><w:fldSimple w:instr=\" PAGE \"><w:sdt x:note=\"changed-opaque\"><w:sdtPr><w:tag w:val=\"fixed\"/></w:sdtPr><w:sdtContent x:note=\"content-original\"><w:r><w:rPr><w:b/></w:rPr><w:t>A</w:t></w:r></w:sdtContent></w:sdt></w:fldSimple></w:p>",
      "direct_equal": false
    },
    "unselected_field_root_negative": {
      "original": "<w:p xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:x=\"urn:f387:opaque\"><w:fldSimple w:instr=\" PAGE \" x:outside=\"left\"><w:sdt x:note=\"root-original\"><w:sdtPr><w:tag w:val=\"fixed\"/></w:sdtPr><w:sdtContent x:note=\"content-original\"><w:r><w:rPr><w:b/></w:rPr><w:t>A</w:t></w:r></w:sdtContent></w:sdt></w:fldSimple></w:p>",
      "edited": "<w:p xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:x=\"urn:f387:opaque\"><w:fldSimple w:instr=\" PAGE \" x:outside=\"right\"><w:sdt x:note=\"root-original\"><w:sdtPr><w:tag w:val=\"fixed\"/></w:sdtPr><w:sdtContent x:note=\"content-original\"><w:r><w:rPr><w:b/></w:rPr><w:t>A</w:t></w:r></w:sdtContent></w:sdt></w:fldSimple></w:p>",
      "direct_equal": false,
      "premise": "Outside all four control pieces, remains exact legacy core"
    },
    "unselected_content_child_negative": {
      "original": "<w:p xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:x=\"urn:f387:opaque\"><w:fldSimple w:instr=\" PAGE \"><w:sdt x:note=\"root-original\"><w:sdtPr><w:tag w:val=\"fixed\"/></w:sdtPr><w:sdtContent x:note=\"content-original\"><w:r><w:rPr><w:b/></w:rPr><w:t>A</w:t></w:r><x:opaque x:value=\"left\"/></w:sdtContent></w:sdt></w:fldSimple></w:p>",
      "edited": "<w:p xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:x=\"urn:f387:opaque\"><w:fldSimple w:instr=\" PAGE \"><w:sdt x:note=\"root-original\"><w:sdtPr><w:tag w:val=\"fixed\"/></w:sdtPr><w:sdtContent x:note=\"content-original\"><w:r><w:rPr><w:b/></w:rPr><w:t>A</w:t></w:r><x:opaque x:value=\"right\"/></w:sdtContent></w:sdt></w:fldSimple></w:p>",
      "direct_equal": false,
      "premise": "Content descendant is not owned by its sdtContent OPENING"
    },
    "metadata_order_negative": {
      "original": "<w:p xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:x=\"urn:f387:opaque\"><w:fldSimple w:instr=\" PAGE \"><w:sdt x:note=\"root-original\"><w:sdtPr><w:tag w:val=\"fixed\"/></w:sdtPr><w:sdtEndPr><w:rPr><w:i/></w:rPr></w:sdtEndPr><w:sdtContent x:note=\"content-original\"><w:r><w:rPr><w:b/></w:rPr><w:t>A</w:t></w:r></w:sdtContent></w:sdt></w:fldSimple></w:p>",
      "edited": "<w:p xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:x=\"urn:f387:opaque\"><w:fldSimple w:instr=\" PAGE \"><w:sdt x:note=\"root-original\"><w:sdtEndPr><w:rPr><w:i/></w:rPr></w:sdtEndPr><w:sdtPr><w:tag w:val=\"fixed\"/></w:sdtPr><w:sdtContent x:note=\"content-original\"><w:r><w:rPr><w:b/></w:rPr><w:t>A</w:t></w:r></w:sdtContent></w:sdt></w:fldSimple></w:p>",
      "direct_equal": false
    },
    "metadata_comment_negative": {
      "original": "<w:p xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:x=\"urn:f387:opaque\"><w:fldSimple w:instr=\" PAGE \"><w:sdt x:note=\"root-original\"><w:sdtPr><w:tag w:val=\"fixed\"/></w:sdtPr><w:sdtContent x:note=\"content-original\"><w:r><w:rPr><w:b/></w:rPr><w:t>A</w:t></w:r></w:sdtContent></w:sdt></w:fldSimple></w:p>",
      "edited": "<w:p xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:x=\"urn:f387:opaque\"><w:fldSimple w:instr=\" PAGE \"><w:sdt x:note=\"root-original\"><w:sdtPr><w:tag w:val=\"fixed\"/><!--changed--></w:sdtPr><w:sdtContent x:note=\"content-original\"><w:r><w:rPr><w:b/></w:rPr><w:t>A</w:t></w:r></w:sdtContent></w:sdt></w:fldSimple></w:p>",
      "direct_equal": false
    },
    "metadata_pi_negative": {
      "original": "<w:p xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:x=\"urn:f387:opaque\"><w:fldSimple w:instr=\" PAGE \"><w:sdt x:note=\"root-original\"><w:sdtPr><w:tag w:val=\"fixed\"/></w:sdtPr><w:sdtContent x:note=\"content-original\"><w:r><w:rPr><w:b/></w:rPr><w:t>A</w:t></w:r></w:sdtContent></w:sdt></w:fldSimple></w:p>",
      "edited": "<w:p xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:x=\"urn:f387:opaque\"><w:fldSimple w:instr=\" PAGE \"><w:sdt x:note=\"root-original\"><w:sdtPr><w:tag w:val=\"fixed\"/><?changed keep?></w:sdtPr><w:sdtContent x:note=\"content-original\"><w:r><w:rPr><w:b/></w:rPr><w:t>A</w:t></w:r></w:sdtContent></w:sdt></w:fldSimple></w:p>",
      "direct_equal": false
    },
    "metadata_absent_empty_negative": {
      "original": "<w:p xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:x=\"urn:f387:opaque\"><w:fldSimple w:instr=\" PAGE \"><w:sdt x:note=\"root-original\"><w:sdtContent x:note=\"content-original\"><w:r><w:rPr><w:b/></w:rPr><w:t>A</w:t></w:r></w:sdtContent></w:sdt></w:fldSimple></w:p>",
      "edited": "<w:p xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:x=\"urn:f387:opaque\"><w:fldSimple w:instr=\" PAGE \"><w:sdt x:note=\"root-original\"><w:sdtPr/><w:sdtContent x:note=\"content-original\"><w:r><w:rPr><w:b/></w:rPr><w:t>A</w:t></w:r></w:sdtContent></w:sdt></w:fldSimple></w:p>",
      "direct_equal": false
    },
    "modeled_id_spelling_positive": {
      "original": "<w:p xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:x=\"urn:f387:opaque\"><w:fldSimple w:instr=\" PAGE \"><w:sdt x:note=\"root-original\"><w:sdtPr><w:id w:val=\"01\"/></w:sdtPr><w:sdtContent x:note=\"content-original\"><w:r><w:rPr><w:b/></w:rPr><w:t>A</w:t></w:r></w:sdtContent></w:sdt></w:fldSimple></w:p>",
      "edited": "<w:p xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:x=\"urn:f387:opaque\"><w:fldSimple w:instr=\" PAGE \"><w:sdt x:note=\"root-original\"><w:sdtPr><w:id w:val=\"1\"/></w:sdtPr><w:sdtContent x:note=\"content-original\"><w:r><w:rPr><w:b/></w:rPr><w:t>A</w:t></w:r></w:sdtContent></w:sdt></w:fldSimple></w:p>",
      "direct_equal": true,
      "premise": "Existing parsed numeric id normalization, not a new lexical guard"
    },
    "foreign_same_local_negative": {
      "original": "<w:p xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:x=\"urn:f387:opaque\"><w:fldSimple w:instr=\" PAGE \"><w:sdt x:note=\"root-original\"><w:sdtPr><w:tag w:val=\"fixed\"/></w:sdtPr><w:sdtContent x:note=\"content-original\"><w:r><w:rPr><w:b/></w:rPr><w:t>A</w:t></w:r></w:sdtContent></w:sdt></w:fldSimple></w:p>",
      "edited": "<w:p xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:x=\"urn:f387:opaque\"><w:fldSimple w:instr=\" PAGE \"><w:sdt x:note=\"root-original\"><w:sdtPr><f:tag xmlns:f=\"urn:f387:foreign\" f:val=\"fixed\"/></w:sdtPr><w:sdtContent x:note=\"content-original\"><w:r><w:rPr><w:b/></w:rPr><w:t>A</w:t></w:r></w:sdtContent></w:sdt></w:fldSimple></w:p>",
      "direct_equal": false
    },
    "unbound_attribute_legacy_compatibility": {
      "source": "<w:p xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:x=\"urn:f387:opaque\"><w:fldSimple w:instr=\" PAGE \"><w:sdt z:note=\"keep\"><w:sdtPr><w:tag w:val=\"fixed\"/></w:sdtPr><w:sdtContent x:note=\"content-original\"><w:r><w:rPr><w:b/></w:rPr><w:t>A</w:t></w:r></w:sdtContent></w:sdt></w:fldSimple></w:p>",
      "scope": "pure lower helper compatibility input only, not Native/Source support",
      "expect": "new observation.facts equals actual old helper Result including existing tolerated unbound representation, no new schema Err"
    },
    "old_attribute_error_before_later_marker": {
      "source": "<w:p xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:x=\"urn:f387:opaque\"><w:fldSimple w:instr=\" PAGE \"><w:sdt x:note=\"&bad;\"><w:sdtPr><w:tag w:val=\"fixed\"/></w:sdtPr><w:sdtContent x:note=\"content-original\"><w:r><w:rPr><w:b/></w:rPr><w:t>A</w:t></w:r></w:sdtContent></w:sdt><w:r><w:fldChar w:fldCharType=\"later-bad\"/></w:r></w:fldSimple></w:p>",
      "expect": "actual old helper enum/cause exactly, observation cannot replace it with a site/index error",
      "scope": "valid real Native model first, corrupted raw helper source only. No constructor/setup refusal credit"
    },
    "private_site_sensitivities": {
      "mutations": [
        "omit one selected piece",
        "overlap owned legacy ranges",
        "repeat selected control site",
        "redirect a site to equal-text neighbor",
        "change current role/story/path/slot/result route",
        "corrupt fact-index rebase",
        "use a stale metadata record after rollback",
        "give content descendants to content OPENING",
        "reuse a cell from another actual source scope",
        "drop one required metadata consumer"
      ],
      "expect": "owning Error::Other comparison cannot correlate expected Field source policy, staged display AND metadata unchanged",
      "authority": "private actual captured objects only, never new Source/owner factory"
    },
    "conversion_and_first_error": {
      "positive": "existing genuine unchanged-control simple/complex counterpart, all actual source/conversion proof retained",
      "negative": "existing nested conversion source-budget competitor remains prior to receipt reconciliation; no waiver, no GREEN from old Err",
      "limits": "Do not infer unexecuted compound runtime outcomes or manufacture a new whole-record conversion allowance"
    },
    "known_tag_form_equivalence": {
      "original": "<w:p xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:x=\"urn:f387:opaque\"><w:fldSimple w:instr=\" PAGE \"><w:sdt x:note=\"root-original\"><w:sdtPr><w:tag w:val=\"fixed\"/></w:sdtPr><w:sdtContent x:note=\"fixed\"><w:r><w:rPr><w:b/></w:rPr><w:t>A</w:t></w:r></w:sdtContent></w:sdt></w:fldSimple></w:p>",
      "edited": "<w:p xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:x=\"urn:f387:opaque\"><w:fldSimple w:instr=\" PAGE \"><w:sdt x:note=\"root-original\"><w:sdtPr><w:tag w:val=\"fixed\"></w:tag></w:sdtPr><w:sdtContent x:note=\"fixed\"><w:r><w:rPr><w:b/></w:rPr><w:t>A</w:t></w:r></w:sdtContent></w:sdt></w:fldSimple></w:p>",
      "direct_equal": true,
      "premise": "Known tag lexical form is source proof, not an invented stricter guard"
    },
    "modeled_binding_attribute_order_equivalence": {
      "original": "<w:p xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:x=\"urn:f387:opaque\"><w:fldSimple w:instr=\" PAGE \"><w:sdt x:note=\"root-original\"><w:sdtPr><w:dataBinding w:prefixMappings=\"xmlns:a='urn:a'\" w:xpath=\"/a:root\" w:storeItemID=\"{00000000-0000-0000-0000-000000000001}\"/></w:sdtPr><w:sdtContent x:note=\"fixed\"><w:r><w:rPr><w:b/></w:rPr><w:t>A</w:t></w:r></w:sdtContent></w:sdt></w:fldSimple></w:p>",
      "edited": "<w:p xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:x=\"urn:f387:opaque\"><w:fldSimple w:instr=\" PAGE \"><w:sdt x:note=\"root-original\"><w:sdtPr><w:dataBinding w:storeItemID=\"{00000000-0000-0000-0000-000000000001}\" w:xpath=\"/a:root\" w:prefixMappings=\"xmlns:a='urn:a'\"/></w:sdtPr><w:sdtContent x:note=\"fixed\"><w:r><w:rPr><w:b/></w:rPr><w:t>A</w:t></w:r></w:sdtContent></w:sdt></w:fldSimple></w:p>",
      "direct_equal": true,
      "premise": "Known modeled attribute ordering follows CT_DataBinding typed equality, all ordered source attrs still observed"
    },
    "opaque_unicode_same_context_positive": {
      "original": "<w:p xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:x=\"urn:f387:opaque\"><w:fldSimple w:instr=\" PAGE \"><q:sdt xmlns:q=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:w=\"urn:f387:foreign\" x:note=\"\u00e9\ud83d\ude42\"><q:sdtPr><q:tag q:val=\"fixed\"/></q:sdtPr><q:sdtContent x:note=\"content-original\"><q:r><q:rPr><q:b/></q:rPr><q:t>A</q:t></q:r></q:sdtContent></q:sdt></w:fldSimple></w:p>",
      "edited": "<w:p xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:x=\"urn:f387:opaque\"><w:fldSimple w:instr=\" PAGE \"><r:sdt xmlns:q=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:w=\"urn:f387:foreign\" x:note=\"\u00e9\ud83d\ude42\"><r:sdtPr><r:tag r:val=\"fixed\"/></r:sdtPr><r:sdtContent x:note=\"content-original\"><r:r><r:rPr><r:b/></r:rPr><r:t>A</r:t></r:r></r:sdtContent></r:sdt></w:fldSimple></w:p>",
      "direct_equal": true,
      "premise": "Entire actual maps equal, UTF8 source offsets checked, no new foreign QName grammar"
    },
    "opaque_unicode_value_negative": {
      "original": "<w:p xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:x=\"urn:f387:opaque\"><w:fldSimple w:instr=\" PAGE \"><q:sdt xmlns:q=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:w=\"urn:f387:foreign\" x:note=\"\u00e9\ud83d\ude42\"><q:sdtPr><q:tag q:val=\"fixed\"/></q:sdtPr><q:sdtContent x:note=\"content-original\"><q:r><q:rPr><q:b/></q:rPr><q:t>A</q:t></q:r></q:sdtContent></q:sdt></w:fldSimple></w:p>",
      "edited": "<w:p xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:x=\"urn:f387:opaque\"><w:fldSimple w:instr=\" PAGE \"><r:sdt xmlns:q=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:w=\"urn:f387:foreign\" x:note=\"\u00e9\ud83d\ude43\"><r:sdtPr><r:tag r:val=\"fixed\"/></r:sdtPr><r:sdtContent x:note=\"content-original\"><r:r><r:rPr><r:b/></r:rPr><r:t>A</r:t></r:r></r:sdtContent></r:sdt></w:fldSimple></w:p>",
      "direct_equal": false
    },
    "simple_opaque_partition_retains_core": {
      "original": "<w:p xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:x=\"urn:f387:opaque\"><w:fldSimple w:instr=\" PAGE \"><w:sdt x:note=\"root-original\"><w:sdtPr><w:tag w:val=\"fixed\"/></w:sdtPr><w:sdtContent x:note=\"fixed\"><w:r><w:rPr><w:b/></w:rPr><w:t>A</w:t></w:r><!--core--><?keep same?><x:opaque x:value=\"same\"/></w:sdtContent></w:sdt></w:fldSimple></w:p>",
      "edited": "<w:p xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:x=\"urn:f387:opaque\"><w:fldSimple w:instr=\" PAGE \"><w:sdt x:note=\"root-original\"><w:sdtPr><w:tag w:val=\"fixed\"/></w:sdtPr><w:sdtContent x:note=\"fixed\"><w:r><w:rPr><w:b/></w:rPr><w:t>A</w:t></w:r><!--core--><?keep same?><x:opaque x:value=\"changed\"/></w:sdtContent></w:sdt></w:fldSimple></w:p>",
      "direct_equal": false,
      "lower_premise": "(fldSimple,sdt) is legacy opaque. New observation.facts equals old helper byte-for-byte. The sole maximal control partition owns its old fact, retains comment/PI/complete opaque child in core, and models only genuinely qualified typed routes. No partition is installed without Native actual model/display coverage."
    },
    "partition_coverage_missing_negative": {
      "source_literal_ref": "simple_opaque_partition_retains_core.original",
      "mutation": "Remove exactly one captured modeled-node coverage path after real capture. No Source construction or input modification.",
      "expected": "Private new correlation error, no partial expected display or metadata mutation; strict original legacy view remains available. Missing proof cannot count as support or a lower observer setup refusal."
    },
    "partition_nested_control_ownership": {
      "source": "<w:p xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:x=\"urn:f387:opaque\"><w:fldSimple w:instr=\" PAGE \"><w:sdt x:note=\"root-original\"><w:sdtPr><w:tag w:val=\"fixed\"/></w:sdtPr><w:sdtContent x:note=\"fixed\"><w:r><w:rPr><w:b/></w:rPr><w:t>A</w:t></w:r><w:sdt><w:sdtPr><w:tag w:val=\"inner\"/></w:sdtPr><w:sdtContent><w:r><w:t>B</w:t></w:r></w:sdtContent></w:sdt></w:sdtContent></w:sdt></w:fldSimple></w:p>",
      "premise": "One old opaque outer fact, one maximal alternative partition, two actual nested structural control sites, each four-piece payload once. No overlapping legacy ranges, one linear coverage/emit walk, distinct actual domains. Mutation of inner opaque/nonpayload remainder stays strict.",
      "expected": "Lower legacy identity exact, Native typed coverage required. Genuine matched original-biased publication then both consumers and destinations remain mandatory, no lower-only success."
    }
  },
  "historical_name_notice": "The inherited nonempty_alias_control.additional_direct_alias_positive string is retained byte-exact under its historical name. Only retained_old_direct_alias_pair determines its new strict-negative expectation.",
  "literal_authentication": {
    "inherited_three_records_byte_equivalent": true,
    "exact_old_alias_operands_preserved": true,
    "row_count": 27,
    "runtime_observations": 0
  }
}
```


## Finite embedded CALLERS.json

```json
{
  "authority": "complete retained caller map plus Q1361 owned sparse-sidecar migration",
  "product_files": [
    "crates/rdocx-oxml/src/properties.rs",
    "crates/rdocx/src/comparison.rs"
  ],
  "public_addition": "one doc-hidden pure observation function and its concrete owned data types, material review required",
  "old_public_signature_changes": [],
  "callers": [
    [
      "lower properties.rs:791",
      "protected_source_residual",
      "signature/output/Result unchanged, Legacy mode in shared existing parser/emitter"
    ],
    [
      "lower properties.rs:791-976",
      "existing residual reader",
      "optional concrete FieldControls observation in same event/attribute/scope loop, no second reader"
    ],
    [
      "lower properties.rs:1085-1151",
      "residual_emit_children",
      "same legacy output plus exact source-owned fact-index ownership, piece-relative observations from same parsed nodes"
    ],
    [
      "lower text.rs:1021",
      "root_attribute_value_prefixes",
      "existing crate-private known MC/xsi roles unchanged, no foreign QName grammar or added public API here"
    ],
    [
      "comparison.rs:9047",
      "field_source_metadata",
      "three old residual call sites use new observed bridge, preserve run-read then shell-read and shell-first result order; owns Option<FieldMetadataProjection>, mutable local reborrows for both child extractions, moves final sparse proof into result"
    ],
    [
      "comparison.rs:9081 and9179",
      "source_without_text_properties/source_without_run_root_attributes",
      "same actual reads/edits, retain selected token/path projection during existing event loop; sole XML owner is returned String, caller supplies projection.as_mut() temporary borrow, successful production appends actual sparse transforms"
    ],
    [
      "comparison.rs:4185",
      "source_child",
      "existing namespace-closure producer exposes actual selected-span/opening-growth projection to metadata path, no added source scan"
    ],
    [
      "comparison.rs:13314/13844",
      "two production field metadata creators",
      "owned observed FieldSourceMetadata with original actual field/source projection binding; own local optional sidecar, preprocess by mutable reborrow then move sidecar into metadata function, Arc insert only after success, hoist inline expression at13844"
    ],
    [
      "comparison.rs:47273",
      "existing field metadata test",
      "compare the exact legacy view, add explicit site checks separately"
    ],
    [
      "comparison.rs:12139",
      "SourceSnapshots.fields",
      "Arc<FieldSourceMetadata>, exact legacy view remains dispatch/source predicate input"
    ],
    [
      "comparison.rs:12840",
      "prepared bind",
      "copy complete owned record with existing proved child association"
    ],
    [
      "comparison.rs:13914/13941/14082",
      "FieldCloneBinding save/install/reverse restore",
      "Some/None and complete immutable record restored on every existing exit"
    ],
    [
      "comparison.rs:14142/17590/27459",
      "field_source_facts and old equality/dispatch",
      "legacy facts only, no weakened shortcut or unproved fast-path receipt"
    ],
    [
      "comparison.rs:9277",
      "SourceMetadata::run",
      "qualified sites factor old field core and field-control records at same field cursor/width, nonqualified legacy exact"
    ],
    [
      "comparison.rs:9481",
      "SourceMetadata::body",
      "optional actual qualified-site decisions, no default qualification"
    ],
    [
      "comparison.rs:10952",
      "guard_source_body_at",
      "actual GuardProjection fields/sites decide factorization, own sidecar maps after current qualification"
    ],
    [
      "comparison.rs:14418/32060",
      "two other SourceMetadata::body callers",
      "None, exact old legacy SourceMetadata behavior"
    ],
    [
      "comparison.rs:9676",
      "GuardField::qualify_display",
      "use prior source-bound control observation, no second container interpretation; preserve structural domains"
    ],
    [
      "comparison.rs:10361",
      "GuardFieldObservation",
      "owned metadata-site handles beside old conversion tuple"
    ],
    [
      "comparison.rs:10380",
      "GuardItem::eq",
      "unchanged full content_metadata conjunct, no guard deleted"
    ],
    [
      "comparison.rs:8600/8564/8849",
      "map_field_metadata_record and encoding consumers",
      "unchanged core field allowance, field-control not mapped by conversion authority; old early Results remain"
    ],
    [
      "revision2 reconcile_field_expected_policy",
      "expected-only dual consumer",
      "validate and stage display plus field-control together, never actual candidate as authority"
    ],
    [
      "revision2 tracked/control/paired/paragraph/host",
      "all existing receipt transactions",
      "same pool/receipt rollback/transfer, source addresses never rebase by output leaf offsets"
    ],
    [
      "comparison.rs:9265/9314/9353/9381/9409/9432",
      "six SourceMetadata recursive methods",
      "final optional qualified decision operand, same borrow only, no stored frame reference"
    ],
    [
      "comparison.rs:9475",
      "paragraph_contains_fields",
      "None on its standalone paragraph walk, no source qualification"
    ],
    [
      "lower text.rs:8911 and17629, content_control.rs:178/1296/1304",
      "existing typed equality",
      "eligible ordered owner/CT_P/control slots plus exact legacy source facts cover the new canonical metadata view; no extra getter or fast receipt"
    ],
    [
      "comparison.rs:12612-12658",
      "graph_owner cached owner/physical runs acquisition",
      "retain selected typed physical paths and modeled coverage during same existing acquisition, no second getter, no inferred control on physical-run-only legacy"
    ],
    [
      "lower properties.rs:1027-1060/1085-1151",
      "observation-only actual control root and maximal partition",
      "legacy known flags/output unchanged; optional root-relative classification uses same tables/tree; strict remainder and modeled coverage required before replacing old indivisible opaque control fact"
    ],
    [
      "comparison.rs:10892/11347/12665",
      "G versus P actual checked-owner lifetime",
      "G guard_graphs true retains coverage at already reached getter, ordinary P adds no getter; original policy pool binds only reached actual publisher typed operands/source/publication proof"
    ],
    [
      "comparison.rs:12458-12526",
      "graph_paragraph/graph_links/graph_control_links",
      "proposed final Option<&mut FieldControlModelCoverage> operand; G graph_owner Some arm supplies actual accumulator; existing accepted-path/control loops retain facts; all other paragraph entries None, recursion reborrow; graphs/results unchanged"
    ],
    [
      "comparison.rs:4185-4230, field metadata calls9056/9060",
      "source_child_observed proposed substantive scanner core",
      "existing source_child two-operand compatibility entry delegates None, no68-call/test migration; only reached metadata extraction uses Some; no duplicate parser; actual source namespace origins and produced root opening growth retained; explicit Option<(&mut FieldMetadataProjection, usize)> parent view and owned (String, Option<usize>) result, successive sibling child views do not overwrite their parent handle"
    ]
  ],
  "no_new_source_getter_or_quota": true,
  "legacy_parser_invocations": "same actual old source sites, replacement not parallel read",
  "material_corrected_direct_classification": "Exact old additional_direct_alias_positive input is retained as strict negative. New known-only and identical-full-map positives are independently frozen.",
  "opaque_policy": "Complete old effective context for opaque values/subtrees. No new foreign QName grammar.",
  "primitive_counts": "No new Source/getter/capture/whole-source reader invocation. Same residual call sites use observed mode.",
  "legacy_census_file": "LEGACY-CALLER-CENSUS.txt",
  "legacy_unchanged_calls": {
    "comparison_nonfield": [
      3429,
      3436,
      9040,
      9468,
      9884,
      10086,
      16505
    ],
    "comparison_existing_test_or_diagnostic": [
      13104,
      13442,
      13509,
      13576,
      13641,
      34030,
      51820,
      51848
    ],
    "revision": [
      4212
    ],
    "lower_existing_test": [
      1160
    ]
  },
  "migrate_only_existing_field_metadata_calls": [
    9061,
    9072,
    9076
  ],
  "projection_helper_callers": {
    "source_without_text_properties": {
      "Some": [
        13305,
        13845
      ],
      "None": [
        47274
      ]
    },
    "source_without_run_root_attributes": {
      "same_projection": [
        13310
      ]
    },
    "source_child": "68 existing textual sites unchanged interface; only field_source_metadata extraction adopts substantive observed core",
    "graph_paragraph": {
      "Some": [
        12628
      ],
      "None": [
        12533,
        12566,
        12586,
        12602
      ]
    },
    "graph_links_control_links": "same actual recursive accumulator, no new walk"
  },
  "q1361_exact_signatures": {
    "source_child": "fn source_child(parent: &str, span: Range<usize>) -> Result<String>",
    "source_child_observed": "fn source_child_observed(parent: &str, span: Range<usize>, projection: Option<(&mut FieldMetadataProjection, usize)>) -> Result<(String, Option<usize>)>",
    "field_source_metadata": "fn field_source_metadata(view: &str, complex: bool, projection: Option<FieldMetadataProjection>) -> Result<FieldSourceMetadata>",
    "source_without_text_properties": "fn source_without_text_properties(xml: &str, inherited: &NamespaceBindings, projection: Option<&mut FieldMetadataProjection>) -> Result<String>",
    "source_without_run_root_attributes": "fn source_without_run_root_attributes(xml: &str, projection: Option<&mut FieldMetadataProjection>) -> Result<String>"
  },
  "q1361_ownership": "OWNERSHIP2.md, embedded in full image. Projection owns no full XML buffer. Existing returned String is sole XML owner. Temporary as_mut reborrows end at each call. Source metadata consumes projection and moves it into immutable Arc-backed record.",
  "q1361_sites": [
    {
      "line": 13305,
      "input": "existing format opening/raw/closing",
      "projection": "owned real-occurrence sidecar, as_mut for preprocessing",
      "output": "owned view plus owned sparse p"
    },
    {
      "line": 13310,
      "input": "&view if shared actual Field",
      "projection": "same p.as_mut()",
      "output": "replacement owned view and sparse Edits"
    },
    {
      "line": 13314,
      "input": "&view",
      "projection": "move p",
      "output": "owned record into Arc at existing successful insertion"
    },
    {
      "line": 13844,
      "input": "hoisted existing field_result_source_paragraph result then preprocessing",
      "projection": "owned real occurrence p, as_mut then move p",
      "output": "owned metadata record into Arc after success"
    },
    {
      "line": 9056,
      "input": "view and unique actual simple span",
      "projection": "projection.as_mut().zip(main_view)",
      "output": "owned field_xml plus scalar field_view"
    },
    {
      "line": 9060,
      "input": "&field_xml and each actual Run span",
      "projection": "projection.as_mut().zip(field_view)",
      "output": "owned actual plus scalar run_view, no held p borrow"
    },
    {
      "line": 9061,
      "input": "actual.as_bytes()",
      "projection": "owned lower observation joined to run_view after old Result",
      "output": "moved staged facts/sites, actual drops"
    },
    {
      "line": 9072,
      "input": "existing remainder after shell move/removals/splice",
      "projection": "remainder_view from actual sparse transform",
      "output": "shell-first vector and checked rebased staged Runs"
    },
    {
      "line": 9076,
      "input": "complex view.as_bytes()",
      "projection": "main_view",
      "output": "single observed old read and final moved p"
    },
    {
      "line": 47273,
      "input": "unchanged old test",
      "projection": "None for both optional operands",
      "output": "exact facts.legacy"
    }
  ]
}
```


## Finite embedded COMMANDS.json

```json
{
  "execution_granted": false,
  "authority": "prospective only, separate source review and Root compiler grant required",
  "workdir": "/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x387-codex",
  "environment": {
    "PATH_prefix": "/Users/atulsharma/.rustup/toolchains/1.97.1-aarch64-apple-darwin/bin",
    "RUST_MIN_STACK": "8388608",
    "CARGO_TARGET_DIR": "/private/tmp/rdocx-s961-f387-target"
  },
  "cargo": "/Users/atulsharma/.rustup/toolchains/1.97.1-aarch64-apple-darwin/bin/cargo",
  "builds": [
    {
      "crate": "rdocx-oxml",
      "argv": [
        "test",
        "-p",
        "rdocx-oxml",
        "--all-features",
        "--lib",
        "--no-run",
        "--locked",
        "--offline",
        "--jobs",
        "2",
        "--message-format=json"
      ],
      "selector": "properties::tests::f387_field_control_sites_keep_legacy_and_opaque_facts"
    },
    {
      "crate": "rdocx",
      "argv": [
        "test",
        "-p",
        "rdocx",
        "--all-features",
        "--lib",
        "--no-run",
        "--locked",
        "--offline",
        "--jobs",
        "2",
        "--message-format=json"
      ],
      "affected_existing_selectors": [
        "comparison::tests::protected_formatting_field_guard_keeps_opaque_and_qname_facts",
        "comparison::tests::protected_formatting_field_guard_keeps_fragment_domains",
        "comparison::tests::protected_formatting_guard_and_snapshot_first_errors",
        "comparison::tests::protected_formatting_field_guard_source_work_is_bounded"
      ]
    }
  ],
  "original_seven_preserved": [
    "comparison::tests::protected_formatting_q194_owner_maps_keep_real_optional_bridges",
    "comparison::tests::protected_formatting_complex_paragraph_publishes_supported_run_delta",
    "comparison::tests::protected_formatting_inline_control_publishes_supported_run_delta",
    "comparison::tests::protected_formatting_shared_field_results_keep_physical_owners",
    "comparison::tests::protected_formatting_mixed_field_keeps_cached_control",
    "comparison::tests::protected_formatting_untyped_shared_markers_keep_ordinary_policy",
    "comparison::tests::protected_formatting_field_and_outer_control_keep_separate_ignore_policies"
  ],
  "safeguards": [
    "one compiler lane granted by Root",
    "actual successful build-finished and exact manifest/lib/test artifact",
    "copy/hash real executable",
    "positive exact catalogue then body",
    "no stale fallback",
    "stop first unexpected setup/compile/semantic frontier",
    "no inference that101 is RED or old Err is support GREEN"
  ],
  "strict_scoped": [
    "rdocx-oxml",
    "rdocx"
  ],
  "full_acceptance": "all inherited Native/Python/CLI/schema/Word/hash49/resource/RSS/installed/SemVer/full riders retained",
  "artifact_selection": {
    "successful_build_finished": true,
    "compiler_artifact_manifest_path": "exact corresponding workdir/crates/<crate>/Cargo.toml",
    "target_kind": [
      "lib"
    ],
    "profile_test": true,
    "executable": "non-null unique actual artifact, copied and hashed before exact positive --list --exact catalogue/body",
    "package_id": "record actual JSON value, no guessed suffix",
    "fallback": "none if build/setup fails"
  }
}
```


## Finite embedded LEGACY-CALLER-CENSUS.txt

```text
/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x387-codex/crates/rdocx-oxml/src/properties.rs:791:pub fn protected_source_residual(
/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x387-codex/crates/rdocx-oxml/src/properties.rs:1160:        protected_source_residual(
/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x387-codex/crates/rdocx/src/comparison.rs:3429:                    rdocx_oxml::properties::protected_source_residual(source.as_bytes(), &[])?,
/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x387-codex/crates/rdocx/src/comparison.rs:3436:                held.section_source = Some(rdocx_oxml::properties::protected_source_residual(
/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x387-codex/crates/rdocx/src/comparison.rs:9040:    Ok(rdocx_oxml::properties::protected_source_residual(
/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x387-codex/crates/rdocx/src/comparison.rs:9061:            result_facts.extend(rdocx_oxml::properties::protected_source_residual(
/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x387-codex/crates/rdocx/src/comparison.rs:9072:            rdocx_oxml::properties::protected_source_residual(remainder.as_bytes(), &[])?;
/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x387-codex/crates/rdocx/src/comparison.rs:9076:        rdocx_oxml::properties::protected_source_residual(view.as_bytes(), &[])?
/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x387-codex/crates/rdocx/src/comparison.rs:9468:                rdocx_oxml::properties::protected_source_residual(contextual.as_bytes(), &[])?,
/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x387-codex/crates/rdocx/src/comparison.rs:9884:                    residual.extend(rdocx_oxml::properties::protected_source_residual(
/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x387-codex/crates/rdocx/src/comparison.rs:10086:                        property_residual = rdocx_oxml::properties::protected_source_residual(
/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x387-codex/crates/rdocx/src/comparison.rs:13104:                serde_json::json!({"kind":"paragraph","source":xml,"model":format!("{paragraph:?}"),"existing_owning_residual":format!("{:?}",rdocx_oxml::properties::protected_source_residual(xml.as_bytes(),&[]))}),
/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x387-codex/crates/rdocx/src/comparison.rs:13442:                serde_json::json!({"kind":"table","source":xml,"model":format!("{table:?}"),"existing_owning_residual":format!("{:?}",rdocx_oxml::properties::protected_source_residual(xml.as_bytes(),&[]))}),
/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x387-codex/crates/rdocx/src/comparison.rs:13509:                serde_json::json!({"kind":"row","source":xml,"model":format!("{row:?}"),"existing_owning_residual":format!("{:?}",rdocx_oxml::properties::protected_source_residual(xml.as_bytes(),&[]))}),
/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x387-codex/crates/rdocx/src/comparison.rs:13576:                serde_json::json!({"kind":"cell","source":xml,"model":format!("{cell:?}"),"existing_owning_residual":format!("{:?}",rdocx_oxml::properties::protected_source_residual(xml.as_bytes(),&[]))}),
/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x387-codex/crates/rdocx/src/comparison.rs:13641:                serde_json::json!({"kind":"control","source":xml,"model":format!("{control:?}"),"existing_owning_residual":format!("{:?}",rdocx_oxml::properties::protected_source_residual(xml.as_bytes(),&[]))}),
/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x387-codex/crates/rdocx/src/comparison.rs:16505:    Ok(rdocx_oxml::properties::protected_source_residual(
/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x387-codex/crates/rdocx/src/comparison.rs:34030:                            rdocx_oxml::properties::protected_source_residual(
/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x387-codex/crates/rdocx/src/comparison.rs:39640:    fn prior_absent_reject_uses_shared_protected_source_residual() {
/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x387-codex/crates/rdocx/src/comparison.rs:51820:                "source_residual":format!("{:?}",rdocx_oxml::properties::protected_source_residual(original.package.get_part(&original.doc_part_name).unwrap(),&[]))}),
/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x387-codex/crates/rdocx/src/comparison.rs:51848:                            "residual":format!("{:?}",rdocx_oxml::properties::protected_source_residual(reopened.package.get_part(&reopened.doc_part_name).unwrap(),&[]))}),
/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x387-codex/crates/rdocx/src/revision.rs:4212:            if !rdocx_oxml::properties::protected_source_residual(&current, &inherited)?.is_empty()
```


## Finite embedded ACTUAL-CALLS2.txt

```text
comparison.rs:3437:                    source_child(&source, span.clone())?.as_bytes(),
comparison.rs:4185:fn source_child(parent: &str, span: Range<usize>) -> Result<String> {
comparison.rs:4739:                    let closed = source_child(source, node.start..node.end)?;
comparison.rs:9047:fn field_source_metadata(view: &str, complex: bool) -> Result<Vec<String>> {
comparison.rs:9056:        let field_xml = source_child(view, simple[0].clone())?;
comparison.rs:9060:            let actual = source_child(&field_xml, span.clone())?;
comparison.rs:9081:fn source_without_text_properties(xml: &str, inherited: &NamespaceBindings) -> Result<String> {
comparison.rs:9179:fn source_without_run_root_attributes(xml: &str) -> Result<String> {
comparison.rs:9459:            let child = source_child(xml, span)?;
comparison.rs:10602:        let closed = source_child(&source.scoped, span)?;
comparison.rs:11229:    let scoped = source_child(xml, span.clone())?;
comparison.rs:13161:                        &source_child(&parent, span)?,
comparison.rs:13305:                    let view = source_without_text_properties(
comparison.rs:13310:                        source_without_run_root_attributes(&view)?
comparison.rs:13314:                    let facts = field_source_metadata(&view, field.is_complex())?;
comparison.rs:13406:            self.control(control, &source_child(xml, span)?)?;
comparison.rs:13472:            self.row(row, &source_child(xml, span)?)?;
comparison.rs:13499:            self.control(control, &source_child(xml, span)?)?;
comparison.rs:13539:            self.cell(cell, &source_child(xml, span)?)?;
comparison.rs:13566:            self.control(control, &source_child(xml, span)?)?;
comparison.rs:13599:            let source = source_child(xml, span.clone())?;
comparison.rs:13664:        let payload = source_child(xml, span.clone())?;
comparison.rs:13725:            let source = source_child(&payload, span.clone())?;
comparison.rs:13844:                                field_source_metadata(
comparison.rs:13845:                                    &source_without_text_properties(
comparison.rs:14934:                let raw = source_child(&wrapper, span.clone())?;
comparison.rs:15368:            let source = source_child(xml, span.clone())?;
comparison.rs:15551:            let child = source_child(source, span.clone())?;
comparison.rs:15571:        let child = source_child(after, span.clone())?;
comparison.rs:16807:                        output.push_str(&source_child(&content_source.scoped, source_span)?);
comparison.rs:16831:                let closed = source_child(generated, span.clone())?;
comparison.rs:17079:        let properties = source_child(paragraph, properties_span.clone())?;
comparison.rs:17098:        let run_properties = source_child(properties, run_span.clone())?;
comparison.rs:17735:                || source_child(captured, span)? != actual.scoped
comparison.rs:19092:            || source_child(actual, qualified.run.clone()).ok()? != record.scoped
comparison.rs:21867:            &source_child(output, control_spans[index].clone())?,
comparison.rs:24429:                        Some(&source_child(&source, row_spans[i].clone())?),
comparison.rs:24468:                &source_child(&output, spans[index].clone())?,
comparison.rs:24601:    let actual_content = source_child(original_xml, content_span)?;
comparison.rs:24684:        .map(|span| marked_cell_xml(&source_child(&xml, span)?, kind, metadata))
comparison.rs:24701:            let source = source_child(cell, span)?;
comparison.rs:24707:                    let scoped = source_child(&paragraph, span.clone())?;
comparison.rs:24720:            let scoped_table = source_child(&cell, span)?;
comparison.rs:24724:                .map(|span| marked_row_xml(&source_child(table, span)?, kind, metadata))
comparison.rs:24821:                &source_child(&output, cell_spans[index].clone())?,
comparison.rs:24855:                &source_child(&output, control_spans[index].clone())?,
comparison.rs:25350:                let source = source_child(original_xml, spans[i].1.clone())?;
comparison.rs:25762:                let source = source_child(original_xml, span.clone())?;
comparison.rs:25910:            let scoped_content = source_child(original_xml, content_span.clone())?;
comparison.rs:26047:        let scoped_content = source_child(original_xml, content_span.clone())?;
comparison.rs:28959:            .map(|span| source_child(&source.scoped, span.clone()))
comparison.rs:30033:        let old = source_child(&source, old.clone())?;
comparison.rs:30034:        let generated = source_child(&output, generated.clone())?;
comparison.rs:31902:            let closed = source_child(&source.scoped, span.clone())?;
comparison.rs:31935:            let closed = source_child(&source.scoped, span.clone())?;
comparison.rs:33653:                source_child(&source, span.clone()).unwrap()
comparison.rs:33894:        let pxml = source_child(
comparison.rs:40062:        let body = source_child(xml, start..end).unwrap();
comparison.rs:40063:        let paragraph_xml = source_child(
comparison.rs:40450:        let body_xml = source_child(xml, body_start..body_end).unwrap();
comparison.rs:40457:        let paragraph = source_child(&body_xml, paragraphs[0].clone()).unwrap();
comparison.rs:40460:        let run = source_child(&paragraph, runs[0].clone()).unwrap();
comparison.rs:41228:            let closed = source_child(raw, span).unwrap();
comparison.rs:42954:        let run = source_child(
comparison.rs:45925:                                    source_child(capture, r.run.clone()).ok().as_deref()
comparison.rs:47273:                super::field_source_metadata(
comparison.rs:47274:                    &super::source_without_text_properties(view, &vec![]).unwrap(),
comparison.rs:49918:                                    &source_child(
comparison.rs:54088:                let closed = source_child(xml, element.start..element.end).unwrap();
comparison.rs:54767:                    source_child(xml, element.start..element.end)
comparison.rs:55764:                                source_child(xml, e.start..e.end).unwrap().as_bytes(),
comparison.rs:56275:                            source_child(xml, e.start..e.end).unwrap().as_bytes(),
comparison.rs:59451:                    source_child(footer_xml, spans[0].clone())
comparison.rs:61506:                            let closed = source_child(actual, element.start..element.end).unwrap();
comparison.rs:64352:            let body = source_child(xml, body_span).unwrap();
comparison.rs:64517:                    let paragraph_source = source_child(&source[0], span.clone()).unwrap();
comparison.rs:64542:                    let field_source = source_child(&source[0], children[1].1.clone()).unwrap();
comparison.rs:64561:                    let later_source = source_child(&source[0], children[2].1.clone()).unwrap();
```


## F-X387 complete Q1350 and Q1361 mechanism adoption

Root adopts the complete lower observation, strict residual partition, actual source projection and original-biased dual guard mechanism after independent material pass1 and changed ownership pass2 close the sole defect at zero defects, smells and nitpicks. The current complete amendment and inherited controls are operative in the sole approved plan. Actual worker source remains the frozen fcc epoch until normal source implementation begins. No compile, test, Source, LOCAL or final acceptance credit follows this design reconciliation. Preserve all original and new controls, failed epochs, source applicability, separate implementation review and final riders.


## Q-S961-INT-1366, F-X387 initial detached Field source mapping

Confirmed source discovery shows the paragraph metadata creator captures a physical Field occurrence before independently preferring Field::detached_source. The existing lower writer materializes noncontiguous FieldSpanPart ranges, drops outside shared-run pieces and can normalize its ordered cached owner before the adopted Input view begins. Its returned Vec exposes no actual preceding input-to-output mapping. Root adopts the smallest real producer receipt distinguishing retained original intervals from generated bytes and actual output order, without inventing Source authority from equal bytes or Field identity. Disclose any necessary existing text.rs, writer-record or additive bridge scope, exact callers, error priority and measured work before code. Standalone model_field may have no WordSourceMap, and a new enforcing sink cannot silently change old Vec behavior. Preserve all current controls and require different independent changed-contract assessment before affected implementation. The existing S96.1 F-X387 story owns this finding.


## Q-S961-INT-1369, F-X387 Normalization parser needs its completed producer observation

Independent Q1366 material contract pass1 D1 finds that parse_ordered_field_result_observed receives only a constructor and scalar produced-frame index, while actual completed intervals and control overlays remain in a separate recorder receipt. Root adopts one explicit immutable completed observation operand or a concrete caller-side conversion into constructor inputs. Every actual parser call must receive the real frame and overlays after output completion, without a recorder lock held across parsing, inferred output authority or a new source scan. Preserve all prior actual constructor, sink, error, resource and strict-control contracts. A different affected review must close the corrected callable chain before code. The existing S96.1 F-X387 story owns this finding.


## Q-S961-INT-1371, F-X387 completed observation must cross the root paragraph carrier

Independent affected Q1366 contract pass2 D1 finds that the normalization parser and nested FieldProducerRead now carry the completed observation, but WordParagraphReadOutput.producer still accepts only a mutable constructor with no mode or observation. The actual root CT_P read loop therefore cannot forward that data through the declared carrier. Root adopts the existing concrete FieldProducerRead as the root output operand, with explicit mapped and unmapped observed-parser calls, recursive adoption and legacy None compatibility initializers. Inventory the whole actual producer-to-root-to-nested-control chain and all mode-bearing fields and callers, rather than fixing only another endpoint signature. Preserve the closed immutable snapshot, lock-release, Arc, bitmap and all original semantics/work controls. Different affected assessment is required before code. The existing S96.1 F-X387 story owns this finding.


## Q-S961-INT-1373, F-X387 deferred semantic identity continuation needs its observation

Independent Q1366 affected contract pass3 D1 finds that normalization retains deferred fldSimple inside a revision, then its existing identity-retention phase reaches the semantic paragraph read after the proposed root consumption bitmap has already finalized. The amendment incorrectly classifies the actual revision.rs:891 caller as inactive, while text.rs:12348 and revision.rs:1849 reach it conditionally in that same observed operation. Root adopts an explicit observation-bearing private continuation through the actual identity and semantic helpers, correct revision-content coordinate rebase and one root consumption lifetime ending after all required old adoptions. Preserve the old conditional parse position, Results, short recorder locks and genuine inactive None calls. Do not add an eager parse, store borrowed context on a model, reset the bitmap or infer origin from equal bytes or identity. Require different affected full-chain assessment before code. The existing S96.1 F-X387 story owns this finding.


# Prior owned mechanism reconciliation

NONAUTHORITATIVE successor. The complete current canonical prefix is preserved byte-for-byte. The following three precisely owned mechanism clauses retain their earlier proposed replacement meanings under the Q1366 amendment. They supersede only the quoted old wording, without removing any accepted criterion. The Q1373 block further replaces the contradictory prior proposed early-finalization and inactive-deferred-call prescriptions.

## Owned clause 1

Old wording:

Only properties.rs and comparison.rs need product changes for Q1350.

Replacement meaning:

Q1350 retains its properties.rs/comparison.rs mechanism. The independently reviewed Q1366 producer amendment, once adopted, adds only its explicitly disclosed existing lower constructor/writer files and observation API.

## Owned clause 2

Old wording:

The Input view is the exact initial preprocessing argument. origin retains its already selected real payload range and generated shell relationship, so Input is not an assertion that all wrapper bytes came from Source.

Replacement meaning:

The Input view is the exact initial preprocessing argument. Its physical capture to initial raw relationship additionally requires the actual constructor/materialization/final-emission receipt selected in Q1366 below. Origin retains the already selected payload and generated shell relationship, without asserting that detached or normalized bytes are an identity projection or Source.

## Owned clause 3

Old wording:

At comparison.rs13305-13315, preserve the existing real detached/source_replacement/fallback raw selection, UTF8 validation, actual root bindings, field_scopes insertion and generated opening/closing.

Replacement meaning:

At comparison.rs13305-13315, preserve the exact real detached/source_replacement/fallback choice, UTF8 validation, actual root bindings, field_scopes insertion and generated opening/closing through the one observed selection and actual producer receipt selected in Q1366 below. The new bridge replaces the choice rather than adding a getter or another writer call.


## Proposed Q1366 initial Field producer receipt

NONAUTHORITATIVE normal successor contract. This is new authoring, not independent review, source, approval or a preflight-ready patch. The current sole canonical plan remains authoritative until a different full changed-contract assessment and Root adoption. Preserve the entire Q1350/Q1357/Q1361 mechanism, all original A1-A12/7/44/Q1329/Q1335/Q1336 and every27 literal row. The specific material replacements in REPLACEMENTS.json reconcile only the earlier two-file scope and the incomplete physical-capture-to-Input boundary. Existing Input/Edits/Child/Splice, sparse mutable ownership, strict remainder, lower observation, dual consumer, G/P policy and original-biased reconciliation remain.

### Actual two-stage gap and selected minimum

The actual paragraph creator first captures physical_owner[physical_span] at comparison.rs:13273-13286. It then independently chooses detached_source, source_replacement's original raw half or that physical fallback at :13293-13301. Field::detached_source is a writer at lower text.rs:8568. run_field_for_write at :23810 selects FieldSpanPart ranges, repeats shared run shells where required, drops Outside and materializes their ordered concatenation. FieldSpanPart::materialize_source is at :16864. This phase can have no WordSourceMap.

The second transformation is real even after materialization. write_field_with_result_properties at :24562 clones the existing Field and normalizes OrderedFieldResult's paragraph. normalized_from_plan at :7035-7130 writes the current CT_P and reparses it. A typed control opening can be newly emitted rather than copied from a contiguous original interval. A range-only map that labels all normalized bytes generated is not complete enough for the mandatory original-control join. Equal XML, Field identity and occurrence count cannot fill that gap.

Select ONE provenance-only record that follows actual constructor ownership, materialized ranges and real writer events. Retained original byte intervals and generated bytes stay distinct. A generated typed control can separately carry its actual retained constructor occurrence, without claiming its emitted bytes were copied. No original-source, OPC Source, numeric allowance, formatting/view permission, reader-elision or getter authority follows that occurrence record. Existing WordSourceMap is neither seeded nor repurposed.

The existing writer, parser, field clone, normalization, cached-result and final XML operations run once. Add no XML reader, second output production or whole XML/Field/CT_Sdt clone to obtain the record. Record only ranges, typed route/occurrence handles, lengths and sparse opening/namespace origin descriptors while the existing constructors/emissions already know them. Return the already produced XML once. Actual added metadata/counter/lock/route work is charged.

### Concrete pure observation types and additive bridge

Add the following doc-hidden owned observation surface in existing lower text.rs. These are proposals, not current APIs. Public visibility is required only because rdocx consumes them across the existing crate boundary. They are not Source or capability objects. No Python/CLI public callable or existing Rust signature changes.

```rust
#[doc(hidden)]
pub struct FieldComparisonSource {
    pub kind: FieldComparisonSourceKind,
    pub xml: Option<Vec<u8>>,
    pub receipt: FieldProducerReceipt,
}
#[doc(hidden)]
pub enum FieldComparisonSourceKind { Detached, ParsedRaw, PhysicalFallback }
#[doc(hidden)]
pub struct FieldProducerReceipt {
    pub inputs: Vec<FieldProducerInput>,
    pub frames: Vec<FieldProducerFrame>,
    pub controls: Vec<FieldProducerControl>,
    pub final_frame: Option<usize>,
    pub complete: bool,
}
#[doc(hidden)]
pub struct FieldProducerInput {
    pub parent_path: Vec<usize>,
    pub physical: std::ops::Range<usize>,
    pub constructor_slot: usize,
}
#[doc(hidden)]
pub struct FieldProducerFrame {
    pub produced_len: usize,
    pub pieces: Vec<FieldProducerPiece>,
}
#[doc(hidden)]
pub enum FieldProducerPiece {
    Input { input: usize, source: std::ops::Range<usize> },
    Frame { frame: usize, source: std::ops::Range<usize> },
    Generated { len: usize },
}
#[doc(hidden)]
pub struct FieldProducerControl {
    pub input: usize,
    pub original_path: Vec<usize>,
    pub original: std::ops::Range<usize>,
    pub output_frame: usize,
    pub output: std::ops::Range<usize>,
    pub opening: std::ops::Range<usize>,
    pub source_opening_parts: Vec<FieldProducerOpeningSource>,
    pub generated_opening_parts: Vec<std::ops::Range<usize>>,
}
#[doc(hidden)]
pub struct FieldProducerOpeningSource {
    pub input: usize,
    pub source: std::ops::Range<usize>,
    pub output: std::ops::Range<usize>,
}
```

Piece outputs are the ordered prefix lengths in a frame. Inputs and referenced older frames have checked ranges. Generated pieces carry exact lengths. Frames form an append-only acyclic producer DAG, not a byte-per-byte map. Repeated selected input ranges remain repeated pieces, with distinct actual output order. Control overlays are not an alternative coverage map: they identify actual constructor-to-emitter ownership on an already complete byte frame, including a newly generated opening. All offsets are bytes, not typed text positions or metadata fact indices. Opening-source records explicitly distinguish actual input attribute/declaration bytes from their output opening range. They describe constructor-owned semantic transport through the actual writer, including escaping, not a claim that regenerated bytes were copied. Generated opening ranges use the output frame only. All opening ranges are checked within the corresponding opening/frame and actual input. Invalid/incomplete observation sets complete=false and final_frame=None, never a partially complete range list. No XML buffer or model is stored in any receipt.

`FieldComparisonSourceKind::PhysicalFallback` has xml=None and no falsely synthesized lower input frame. Native supplies its already captured physical XML as the unchanged fallback, with that creator's existing actual geometry. Detached/ParsedRaw have the same owned bytes that the old branch would return. No public caller can use forged observation data as Source: Native still requires its actual capture/role/story/path/slot/current-source association and checks every frame and control against that real occurrence before a policy partition may qualify.

Proposed exact method:

```rust
#[doc(hidden)]
pub fn comparison_source_observed(&self) -> Result<FieldComparisonSource>;
```

It owns the existing choice sequence, not an additional getter. The span-bearing arm performs the same detached work acquisition and actual write_run_field once. With no span it performs the same existing source_replacement operation and old Result, retaining only its original raw half as ParsedRaw. An authored/nonparsed source preserves the old None and returns PhysicalFallback. Preserve source_replacement's otherwise discarded actual writer, work/error and drop order. Do not optimize that old writer away because its raw half is selected. Existing public detached_source/source_replacement signatures, old callers and their Vec sinks remain unchanged.

Implement this with substantive private detached/selection cores having an optional provenance recorder, with existing methods passing None and the new bridge selecting it only for its already required production. The core owns actual work creation/producer/return handling. It is not a wrapper that calls an old getter and then scans its returned XML. Count the same actual field acquisition/producer operations, without an extra Field getter, effective-display call or baseline probe.

### Constructor transport independent of WordSourceMap

A receipt starts at real construction, not at a later equal-XML check. Retain a sparse immutable constructor descriptor alongside the existing private Field source/OrderedFieldResult records. It contains no new raw bytes. It is excluded from semantic equality/Debug/source IDs and gives no persistent public identity. Existing Field/ordered-result clones share its Arc or move its route facts. They do not clone another XML/model. New authored Fields begin unbound/generated and cannot be relabeled as parsed input.

Reuse the ACTUAL independent ComplexSourceAssembly transcript at text.rs:16646-16838. It already records ComplexSourceKind and output intervals even when maps=None. At actual complex source assembly/Field construction :15810 and grouped assembly :16140, retain its actual component ranges and parser owner routes. At grouped fallback relocation :16298-16330, transport the individual descriptor through the real source/destination component transcript, including repeated physical shared-run pieces. Do not use a component index outside the owning parser pass as an identity. Materialize a completed owned descriptor before the local arrays are discarded. Incomplete relocation remains unbound, not a complete identity recipe.

For simple-field construction at :12110-12160 and the sibling ordered constructor at :12189, capture the actual existing reader's selected fldSimple/result bounds and the parent event route before its old successful constructor returns. For complex ordered-owner construction at :15038, retain the real transfer of control/revision/run slots and result_range into its OrderedFieldResult descriptor. This transport is structural work in those existing loops, not another parse of raw_xml. Both ordinary and mapped readers collect these small provenance facts. WordSourceMap remains exactly its old Some/None and does not own the new facts.

The constructor descriptor addresses the actual containing parser owner, physical child route/ranges and selected Field slot. When Native later captures that actual live Field occurrence, join these descriptors by the already proved parent/Field occurrence association and recorded physical bounds/route. Require actual reader/constructor transport plus current capture geometry. An owner_id, pointer, equal XML, name/id, source length or same ordinal alone cannot supply it. Byte equality may verify an already proved descriptor but never invent an address or replace missing transport. Original/reread/prepared contexts retain their existing SourceMetadata association rules.

The existing CT_P read output gains producer:Option<FieldProducerRead>, the complete concrete construction context, separate from control_facts/source_maps. Q1371 below supplies the exact root/recursive mode and completed-observation transport. A constructor-only sink is not an effective alternative. This sink records actual event bounds and the chosen typed child slot at the existing adoption point, e.g. text.rs:22205-22231. Its nested CT_Sdt and CT_Revision readers pass the same actual frame/route through their existing substantive read cores. Old read wrappers pass None and keep their public signatures/errors. Field ordered-result constructors use Some and move the completed sparse descriptor into the private ordered owner. No observer invents a successful parse or consumes another event. A failed old constructor drops its partial descriptor and returns the old error.

For later normalization reparsing, use the actual producer's completed control output intervals as constructor inputs. The exact immutable completed observation, caller lock release, Initial/Completed/Incomplete mode and nested adoption operands are defined by Q1369 below, replacing the earlier scalar-only handback. The existing reparse at :7106 assigns each successful typed control from its actual consumed output event range, inheriting the matching produced occurrence token. This is not a join by path equality after the fact. It must cover exactly the actual emitted control span and preserve distinct repeated/nested occurrences. Newly authored controls have generated origin. Missing or ambiguous consumed-range correspondence marks the optional provenance incomplete without changing the old parser Result.

### Concrete private state and model-route discipline

Keep the private recorder in text.rs with these concrete roles:

```rust
pub(crate) struct FieldProducerConstructor {
    inputs: Vec<FieldProducerInput>,
    controls: Vec<FieldProducerNode>,
    completed_consumed: Option<Vec<bool>>,
    continuation: Option<FieldProducerContinuation>, // transient, removed before seal
    complete: bool,
}
pub(crate) struct FieldProducerNode {
    origin: Option<Arc<FieldProducerControlOrigin>>,
    input: Option<usize>,
    physical: std::ops::Range<usize>,
    physical_path: Vec<usize>,
    current_route: Vec<FieldProducerRoute>,
}
pub(crate) enum FieldProducerRoute {
    Run(usize), Field(usize), Control(usize),
    Content(usize), Revision(usize), Paragraph,
}
pub(crate) struct FieldProducerRecorder {
    receipt: FieldProducerReceipt,
    completed_observations: BTreeMap<usize, Arc<FieldProducerCompletedObservation>>,
    constructor: Arc<FieldProducerConstructor>,
    route: Vec<FieldProducerRoute>,
    frame_stack: Vec<usize>,
    pending: bool,
}
```

These private route variants describe actual existing typed writer/constructor slots, not metadata keys or a generalized property registry. Root Paragraph carries its current construction frame. Control/Revision/Field/Content slots are scoped to that owner. The actual parse adoption and write dispatch establish each step. The constructor is rebound on the actual normalization parser handback, not retained against an unrelated new CT_P. Every structural replacement updates route correspondence at the existing operation that replaces/moves the slot. A source control removed by the actual operation has no emitted overlay. A genuinely new child is generated. Same-tag replacement, clone address or equal content cannot inherit a missing node.

In particular replace_ordered_result_text at :12643-12735 keeps controls/revisions but can replace or insert actual runs. Carry control/revision association through their unchanged actual owners, and use its real path/boundary edit to transport any affected nested Field route. Nested normalize_field_owners passes its own recorder frame. Shared owner fan-in/out retains distinct output occurrences even when an original interval repeats. No stored borrowed CT_P/CT_Sdt/Field reference survives a producer call. No metadata is registered on global TLS or looked up by pointer as substitute for a receipt.

The recorder is operation-local and optional. A shared owned synchronization cell may connect the existing work/emission handles to the passive sink only while this one observed bridge is active. Use `Arc<Mutex<FieldProducerRecorder>>` consistently with the existing owned work handles, with a short mutation at each real emitted event. No guard spans an old fallible writer, parser, callback or recursive call. Nonobserved writers allocate no operation recorder, synchronization cell or emission-route stack. The sparse constructor descriptor is nevertheless real new retained metadata on parsed Fields, including ordinary readers, because a later observed writer cannot reconstruct a lost constructor without a new scan. Charge that constructor work even when no observed writer follows. Mutex/Arc/route copy and lock work are counted. This state is not the Native FieldMetadataProjection, which retains its existing no-lock sparse ownership contract. The completed lower receipt is moved into Native once and becomes immutable.

### Actual bytes, passive sink and final emission

Do not replace any old Vec with an enforcing sink or turn standalone model_field into inherited normalized-output work. Add a passive observed Vec sink ONLY to the new observed bridge and its observation-aware ordinary intermediate record mode. It implements the existing std::io::Write, delegates exactly to its sole owned Vec, records successful byte counts and introduces no quota/IO error/Source map. It returns the same underlying XML Vec by move. Ordinary legacy bridge None still uses exactly its old Vec. Existing enforcing NormalizedWordOutput/FieldXmlRecord inherited modes remain their old actual modes and limits.

The passive sink's provenance is explicit producer context, not pointer recognition. Unannotated bytes are generated. For a retained copy, the producer enters a short context naming its actual input/frame range before the same existing write and closes it afterward. Every successful write consumes the next bytes of that known range. Partial writes or old writer failure invalidate the observation and return the actual old failure. They do not fabricate a complete receipt. For generated opening/text/escaped/XML events, record exact successful output lengths and actual constructor-control boundaries. Escaped pieces remain generated syntax/value bytes, with the separate control origin overlay where that actual typed owner is known.

At run_field_for_write, record the actual FieldSpanPart selection immediately after its old successful range decision. Each selected materialization range becomes a Frame/Input piece in actual order. Outside is omitted, repeated shell ranges remain repeated and the actual selected Field index comes from span. This is independent of the optional original_map/detached_map. Preserve all existing original-map/WordSourceMap operations and errors when they are Some.

At normalized_from_plan, observe ordered_paragraph_mapped_xml_in's actual successful CT_P write. Its existing actual sink/limit choice is not changed. The new observer rides its existing output writes, with current typed route set at actual control/revision/nested-field dispatch. At CT_Sdt::write_xml_role_in before/after the real start/properties/content/end emissions, bind the current constructor node to the exact produced full span/opening. Source and generated opening subparts reflect actual source attributes and generated writer closure, never a prefix-spelling heuristic. Nested controls receive distinct constructor slots/paths. Revision writer delegation carries the actual current route/frame into its current paragraph. No extra output writer or XML scan reconstructs those spans.

The current `FieldXmlRecord` gains a separate optional producer frame descriptor, not a WordSourceMap replacement. Its existing new/len/as_bytes/splice/replace_generated/into_bytes/into_word_mapped_parts preserve exact XML and numerical operations. Capture actual append, splice and full replacement recipes after the old successful operation. A replacement Vec must have its real producer frame returned/associated by the producing helper. Do not call a replacement generated if it contains a required retained typed occurrence and then label the receipt complete. Splice composes surviving parent intervals plus the replacement frame, retaining control overlays only through exact selected segments. A whole generated replacement may be complete as bytes but has no copied-control authority unless its actual typed constructor/emitter supplied the overlays.

At final write_field_with_result_properties/write_field_raw_output/lock/root override, retain the actual final producer frame selected by the branch after normalization, instruction/flags/legacy changes and namespace closure. Do not return the tentative pre-normalization materialization frame. Existing Raw/Literal/Escaped recipes issue corresponding producer pieces at their actual write sites. Intermediate algorithm helpers return their real frame to the consuming record through the same optional recorder scope. The scope is bound to that actual returned buffer, not to an equal buffer or last global result. Each recursive helper has a distinct entered output frame and returns it only after its old success.

The old source_replacement raw-half arm returns the original constructor input recipe, not the discarded writer output recipe. The PhysicalFallback arm returns no lower mapping. Every detached arm returns a complete final frame only if the entire actual branch is recorded. Otherwise return the same old XML with receipt.complete=false/final_frame=None and preserve the canonical pending-correlation disposition. Required supported27 controls may not be reclassified as strict/unqualified to hide an incomplete producer. Their actual complete receipt must be demonstrated before fixed credit.

### Exact native integration and old errors

At comparison.rs:13293 replace only the old detached/source_replacement choice with the one observed selection method, AFTER the existing capture_field_occurrence call and its old errors. Preserve the selected XML allocation, UTF8 check, actual bindings/field_scopes insertion, generated paragraph format and preprocessing Result order. PhysicalFallback uses the actual captured bytes exactly as before. Detached/ParsedRaw move their sole Vec into the existing UTF8 borrower and return no duplicate XML storage.

Extend FieldMetadataOrigin with one optional owned FieldProducerReceipt, moved from that actual selection into the existing sparse projection after the capture borrow ends. Input still means the exact formatted preprocessing argument. Its generated wrapper relationship remains explicit. Before resolving Input's original token paths/spans, compose the actual producer frame DAG and control overlays back to the captured physical descriptor. Then apply the unchanged Q1361 downstream Edits/Child/Splice chain. A wholly generated Field cannot gain an original payload site from this composition. Distinct noncontiguous copies of one source interval do not collapse into a single output occurrence.

The other actual creator at comparison.rs:13844 uses its existing field_result_source_paragraph input and existing direct source closure, with no detached writer invocation and no additional Field getter. It retains the old creator-specific initial geometry, explicitly no new detached receipt. All exact source_child/preprocessing signatures, recursive metadata transfer, immutable Arc clone binding, reverse restoration, both original-biased consumers and strict remainder remain as adopted. Legacy field_source_facts returns the exact old legacy vector. No lower provenance frame alone enables G or a P publication receipt.

All observer arithmetic/range/route/coverage failures are pending only, not earlier Results. Old parser/admission/field normalization/resource/UTF8/root/source metadata errors remain at their actual old sites and in the old order. Complete ordinary output Result and all earlier guards finish before an admitted required correlation disposition. Inactive/direct/unproved legacy paths keep strict complete facts. No fallible observer parse, extra Field normalization or enforcing sink can replace an old first error. Old numerical refusal state, constructor/read/output counters, dropped candidate and callback behavior remain exact. New provenance work never refunds, renews or supplies any old allowance.

### Material scope, compatibility and exact caller inventory

Necessary PRODUCT files are existing lower text.rs, content_control.rs and revision.rs, lower properties.rs from the already adopted Q1350 mechanism, and Native comparison.rs. text.rs owns records, bridge, existing readers/constructors/clones/normalizers/writers and passive sink. content_control.rs owns actual nested constructor and CT_Sdt root/content emission route/bounds. revision.rs carries the same concrete optional constructor/writer route through its existing paragraph delegate. properties.rs retains the already approved residual observation/partition bridge and receives no new parser or source semantics from Q1366. No new file/module/crate/trait/generic/public Field is added.

Existing lower document.rs/table.rs need only mechanical None initialization if their WordParagraphReadOutput literals are exhaustive, with no semantic/reader/source change. They are disclosed in the allowed file list rather than edited incidentally. Prefer a concrete read-output Default field to keep existing `..Default::default()` callers unchanged. Enumerate every initializer before implementation. Existing legacy read wrappers and all old public Field/CT_Sdt/revision methods keep signatures. Only the new doc-hidden observation API/types are additive published Rust surface, so final lower/Native/Python/WASM SemVer and package API qualification must explicitly include them.

CALLERS.json binds the actual source census. The key finite migrations are: three existing parse_ordered_field_result production sites plus its declaration. Actual ordered normalization producer and ordinary helper. Two ordered Field constructors and complex source/grouped publication transport. Old run_field_for_write callers, detached/raw replacement and final field writers. FieldXmlRecord ordinary/inherited methods. Actual CT_P read-output declaration/initializers and control/revision adoption. CT_P control/revision emission dispatch and nested CT_Sdt/revision helpers. The one Native paragraph creator. Existing methods with no observation pass None. Any internal signature extension is named in IMPLEMENTATION-SEAMS.md and all current callers either transport that actual recorder or explicitly None. No new public caller may acquire Source or a synthetic Some bridge.

### Work, controls and commands

Preserve all27 embedded LITERALS rows byte-for-byte and all existing selector names/expected strings/outcomes. Add bounded subcases inside the existing lower/Native work/control tests, not a new binary or replacement oracle:

- Actual shared physical run with noncontiguous selected pieces, outside text, repeated root/rPr and two actual Field indexes. The complete final recipe must reflect omission/repetition/order and join only the actual selected control occurrence.
- The same case with ordered cached-result normalization forced before detached output, including a typed/nested control whose opening is emitted anew. Prove constructor token -> materialization -> normalized emitter -> reparse handback -> final output -> Native Input -> final residual partition. A pre-normalization-only receipt or generated-only normalized control must fail the new deciding observation while old XML/Result remains unchanged.
- Ordinary fresh model_field with no WordSourceMap and real mapped Some modes. Actual old None stays None, old budgets/results/counters match, no enforcing sink or Source construction occurs. Public old detached_source/source_replacement and new bridge agree byte-for-byte/Result-for-Result on the same real input.
- Source-created equal-looking controls in different physical slots, repeated selected pieces, nested controls/revision wrappers, generated replacement, aliases/default/shadow/source-vs-generated opening declarations and missing/duplicate/partial recipe negatives. Actual producer/constructor geometry, not text/id/equal XML, decides the positive. Direct private negative follows the genuine positive.
- Scope/error partners at the same actual old admission, detachment, normalization, writer, root/UTF8 and lower metadata boundaries. Observer failure cannot preempt them. First-error controls retain actual state, and required positives cannot pass on Err or incomplete metadata.

Changed work counters increment at actual constructor events/routes, selected interval copies, frame pieces/control overlays, sink writes/bytes, splice/replace lineage, actual normalization emission/reparse handback, route transport and final composition visits. Retain existing parser/getter/model/Source/numeric/output counters separately. No fixed increment substitutes for a scan, and nonobserved writers have no operation recorder allocation. Ordinary parsed constructors still pay their disclosed sparse descriptor allocation. Do not claim zero provenance cost for them. Charge actual Arc/Mutex/scalar/path/namespace copies, DAG/route/index work, String facts and observer byte visits. No second XML parse, full buffer clone or unbounded history/cache is allowed. Keep frames operation-local, and process ordered piece/control lists with advancing cursors rather than every source token against every byte/run/frame. Actual depth is the existing nested owner depth and must retain iterative/current recursion safety and existing resource checks.

Meaningful omission sensitivities separately drop materialization transport, drop normalization's typed-control emitter overlay, drop parser handback, use an identity recipe despite repeated ranges, carry an earlier output frame as final and collapse distinct repeated occurrences. Require genuine old support premises and fail at the actual required producer-to-source/partition assertion. A compilation/setup failure, generic pending error on an unrelated input or changed expected result is not a kill. Restore exact source and obtain affected GREEN before credit.

COMMANDS.json remains byte-identical. Its lower and Native all-features library builds, exact positive catalogues, the original7/four affected existing guards and actual27 controlled predicates remain mandatory. Add no Cargo execution now. Future actual source preflight freezes the complete source/helper/initializer census, proposed typed records, same-input expected observations and separate Source configurations before Root grants the exclusive compiler lane. Lower/Native strict scoped checks cover every changed crate/file. Keep all genuine RED/GREEN/source/artifact/Result and row frontier provenance, failed fcc and old b98 epochs separate.

### HLD, workflow and final debt

Preserve the existing HLD impact list. Reconcile its architecture/source ownership, packaging/preservation, Rust observation API/binding compatibility and testing/work sections with this actual lower producer contract before verification. Metadata describes current intent after implementation, never a new Source allowance or historical results summary. Generated adapters are not hand-edited. No status, worker plan or canonical source is changed by this proposal.

All original A1-A12,7/44/Q195/Q1305/N194/Q1329, Q1335/Q1336, Native/Python/CLI, Source/Field/resource/composition, actual G/P/getter, quiet RSS/timing, immutable49/seven samples, SDK/schema/Word, installed typing/runtime/WASM/package/SemVer, authorized hosted CI and final full/microscope/sprint gates remain. Additional existing-file/public bridge scope needs actual independent material assessment and Root adoption before code. No author self-approval, product prototype, Source receipt, semantic runtime or complete source candidate is supplied. END proposed amendment.


# Q1366 concrete private seams and material migration

NONAUTHORITATIVE proposal. All old call sites are frozen in CALLERS.json. These are selected additions, not existing methods or a compiled patch. No Source permission follows any record. None means no operation observation, not a fabricated unscoped Source.

## Field and constructor storage

Add `producer: Option<Arc<FieldProducerBinding>>` to the PRIVATE Field record and `producer: Option<Arc<FieldProducerConstructor>>` to PRIVATE OrderedFieldResult. FieldProducerBinding owns the immutable constructor Arc and its actual local Field slot. One actual containing-reader arena may serve several shared Fields by separate slots. Keep actual parent route/physical ranges and construction links, not another XML or Field clone.

Every Field initializer must initialize the added private field. Authored Field constructors and unsupported/unbound private test constructors use None. Ordinary parsed Field construction obtains the actual arena/slot only after its containing reader/assembly has successfully established those facts. The `Field::parsed` constructor itself must not mark identity completeness merely from raw_xml or source_id. Its initial binding may be None until the actual parser adoption step. Bind before the old constructor returns its successful owned model. Unknown transport keeps None/pending, never a guessed source.

The current Field uses derived Debug and a manual Clone. Replace the derived Debug with the exact old debug_struct sequence over every preexisting field in original order, omitting only the new producer field. Do the same for OrderedFieldResult if a new descriptor would enter its derived Debug. No source/model/guard Debug string may change due only to observation metadata. Keep actual existing PartialEq/identity methods unchanged and exclude the producer from semantic equality. Field clone's existing substantive walk copies one additional Arc binding, not another Field/XML/control tree. Existing mutation/publication methods which replace source/owner must move or invalidate the binding according to the actual selected producer, never keep a descriptor for a discarded owner. Freeze all initializer, clone, equality and source-replacement sites before implementation.

## Private record and optional state signatures

Use these concrete text.rs additions alongside AMENDMENT's records:

```rust
struct FieldProducerBinding {
    constructor: Arc<FieldProducerConstructor>,
    field_slot: usize,
}
pub(crate) struct FieldProducerFrameScope {
    recorder: Arc<Mutex<FieldProducerRecorder>>,
    frame: usize,
    parent: Option<usize>,
    route_depth: usize,
    kind: FieldProducerScopeKind,
    finished: bool,
}
enum FieldProducerScopeKind { Frame, Route, Control }
struct FieldProducerVec {
    bytes: Vec<u8>,
    recorder: Arc<Mutex<FieldProducerRecorder>>,
    frame: usize,
}
```

FieldProducerVec uses the existing std::io::Write trait, not a new trait. Its write/flush delegate to its one Vec, preserve actual returned byte count/old errors and then observe that successful output. It has no local_limit, constructor allowance, source map, prepaid credit or numerical refusal field. It does not replace any legacy detached_source Vec sink. into_bytes consumes the sink and returns that same Vec with its completed actual frame handle. FieldProducerFrameScope owns no XML. Its Drop marks an unfinished Frame/Control observation incomplete and restores the prior frame/route after ending every lock guard. A Route scope only restores its previous depth and does not require a fake byte-emission finish. Frame/Control scopes call complete() only after their actual old producer/control end succeeds. An old early error therefore cannot publish a complete overlay. It never changes the old operation Result, source/work ledger or candidate. No callback/recursive old call runs while holding a recorder Mutex.

Add an optional `producer: Option<Arc<Mutex<FieldProducerRecorder>>>` to private WordOperationWork and FieldXmlEmission and initialize it at every real constructor/literal, including child/inherited work. Existing constructors initialize None. The new observed selection bridge sets it only for its already acquired actual work. Inherited child work carries the same recorder with an actual nested frame/route, without granting another input. The new state never enters WordFieldInput, WordSourceMap, source_map/generated constructors, FieldOriginRegistry authority or numerical allowance calculation.

Concrete private observer methods in text.rs:

```rust
impl FieldProducerRecorder {
    fn enter_frame(&mut self, produced_from: Option<usize>) -> Option<usize>;
    fn append_input(&mut self, frame: usize, input: usize, range: Range<usize>);
    fn append_frame(&mut self, frame: usize, parent: usize, range: Range<usize>);
    fn append_generated(&mut self, frame: usize, bytes: usize);
    fn splice_frame(&mut self, frame: usize, removed: Range<usize>, inserted: usize);
    fn record_control(&mut self, node: usize, frame: usize,
        output: Range<usize>, opening: Range<usize>);
    fn finish_frame(&mut self, frame: usize, actual_len: usize) -> Option<usize>;
    fn invalidate(&mut self);
}
```

Every method uses checked arithmetic and sets pending/incomplete on observation contradiction. None is not a successful zero frame. append_frame references only a completed older frame and retains complete selected interval/control transport, including repeated slices. splice_frame uses its actual replacement producer frame, not a length-only replacement for required controls. Generated observations have no copied-original authority. Source/opening attribute origin descriptors are recorded from the actual constructor/writer events into the public receipt's corresponding arrays, not inferred by a later parse. finish_frame verifies exact coverage, actual final len and all selected required overlays before returning a complete frame. The observer result is data, not an Oxml Result or a resource counter grant.

A producer establishes its local scope at the ACTUAL call, binds the returned buffer's frame before moving that buffer, and records that frame in its parent. Do not use a mutable global last-result cursor. Nested producers have separate explicit handles in the stack. FieldXmlRecord stores its optional frame handle and shared recorder next to its existing ordinary/inherited byte variant. Its constructor/mutations/returns update that handle only after old success. Old None mode retains exact existing byte type/operations. Its observed ordinary mode uses FieldProducerVec, while inherited mode observes actual existing NormalizedWordOutput successful writes without substituting another enforcing sink. Record old Source operations exactly, not as generated input proof.

## Reader and constructor concrete extension

Extend private `WordParagraphReadOutput<'a>` with `producer: Option<FieldProducerRead<'a>>`. It carries actual mode and immutable completed observation as well as the constructor. Existing exhaustive literals explicitly use producer:None and existing Default literals stay None. Initial Field-specific constructors create the small actual containing-reader arena while their existing event reader is live. They pass Some through the existing CT_P read core, nested control/revision read core and actual typed-adoption step. Metadata allocation on these ordinary parsed constructor paths is real additional work even if a later observed writer never runs.

The two existing initial parse_ordered_field_result constructor sites and its actual normalization-reparse site must use a private observed core with this concrete signature:

```rust
fn parse_ordered_field_result_observed(
    raw: &[u8], prefixes: &[String],
    mapped: Option<&crate::document::WordFieldInput>,
    producer: Option<FieldProducerRead<'_>>,
) -> Result<CT_P>;
```

Move the existing wrapper-allocation/root-read/CT_P body into this core. The old parse_ordered_field_result signature stays as its compatibility entry using producer=None. It is an existing entry, not a new forwarding framework. Actual initial Field constructors pass the complete Initial context. The normalization handback passes the complete Completed or Incomplete context under Q1369/Q1371. Neither a scalar frame nor a constructor-only sink can replace it. The synthetic paragraph opening/closing is generated, and its exact existing prefix_bytes/closing length transport the consumed event coordinates. No new reader or namespace pass is performed. Missing mapped stays None. With Completed, constructor events consume the exact immutable emitted full-control ranges and complete origin/overlay data supplied by Q1369. No recorder lookup, guessed path or equal XML supplies missing data.

For the complex source builders, `ComplexSourceAssembly.transcript` is the independent actual parser-pass component sequence. Retain its real kind/output ranges plus their real containing-reader offsets at the actual push/adoption, then join them BEFORE the parser arrays are dropped. Do not reconstruct those containing offsets from repeated raw byte matches. Carry them through field_span_runs using an additional private optional constructor-binding slice, same order/cardinality as its actual fields/publication vector. Existing callers have no independent producer frame and pass None. The grouped fallback uses the actual relocate_complex_publication-style component association, with complete coverage required. This is provenance transport only and does not change publication_owned or optional original Word maps.

Nested CT_Sdt and CT_Revision read cores gain the same optional concrete construction context: actual parent frame, range base and mutable constructor sink. Their existing public/crate read wrappers keep old signatures and pass None. Existing parser loops pass actual event/adoption ranges through their internal observed core, never re-open XML to discover a path. No new generic observer, trait or callback is introduced. Exact existing function names/line references and callers are in CALLERS.json. The implementation preflight freezes full proposed internal signatures/initializers before code execution and must reject a missing actual carrier rather than fake a source record.

## Writer selection and two real phases

The new public comparison_source_observed method runs the same selection and actual producer order as the Native old branch. Existing detached_source_in and source_replacement_in keep their old signatures for current callers. Their actual writer body moves into an observation-aware substantive core taking the selected optional recorder and existing work, with both old and new consumers. Legacy None mode uses Writer<Vec<u8>> exactly as today. The new Detached branch uses Writer<FieldProducerVec> with the same Writer settings and old actual work. The original raw-half branch still executes the old source_replacement writer and its Result before returning raw bytes. Its returned producer frame selects the constructor original rather than that discarded output.

Record the actual selected ranges immediately after run_field_for_write's successful field_span_parts decision, before the same materialize_source call. Extend the existing private materialization helper with optional frame output at its actual ranges iteration. It uses the same old range/bounds/admission Result and same Vec materialization once. The copied own Field retains that frame alongside the actual constructor binding when span is dropped. No later call treats span=None as proof that its input was originally contiguous.

At ordered_paragraph_mapped_xml_in and paragraph_content_mapped_in, optional work recorder scopes the same actual current paragraph emission. Neither legacy return type changes and no second CT_P writer runs. The caller owns the explicit output frame scope around that actual call and retains its handle with owner.normalized_xml after successful completion. Its normalization parser handback uses that exact frame. Actual CT_P dispatches push current Control/Revision/Field route segments while borrowing the appropriate constructor descriptor, and pop at the existing return/error boundary. Nested CT_Sdt content and revision paragraph writers carry that route through their actual recursive calls. Writer boundaries record only the actual existing typed owner emitted at that point. New or replaced model owners cannot borrow a discarded control's source token.

FieldXmlRecord and every actual helper which creates/splices/replaces a Field output bind its output frame to that actual buffer return. The three recipes that need explicit attention are normalized complex result splice plus instruction edits, ordered-simple flag/instruction/result recipe and its staged fallback, and ordinary unchanged/generated/simple/complex/legacy/lock/root-override branches. The old G/P numerical scopes, source maps and Source Result are not touched. Each helper uses its actual parent scope and selected final frame after its old return. An earlier candidate frame cannot overwrite the final handle.

## Concrete Native addition

FieldMetadataOrigin gains `producer: Option<rdocx_oxml::text::FieldProducerReceipt>`. Move the exact returned receipt at the paragraph selection seam. The sparse FieldMetadataProjection retains its own Strings-free storage, no lower recorder/lock/borrow escapes. Before interpreting Input, resolve the producer DAG plus constructor control overlays into that actual captured occurrence's physical path/span/opening, then apply the existing generated shell and unchanged downstream views. No byte map, extra lower observer call or Field getter is added. The other creator retains its existing geometry and producer=None.

All source-clone/Arc binding and final original-biased consumer signatures remain exactly the adopted Q1361 mechanism. Invalid producer metadata is pending at the existing owning correlation boundary only after the entire old source/guard pipeline. Required supported controls still need a COMPLETE real recipe, never an accepted strict fallback or Err.

## Exact nested observed-core APIs

The concrete nested borrowed operand is confined to one read call:

```rust
pub(crate) struct FieldProducerRead<'a> {
    pub(crate) constructor: &'a mut FieldProducerConstructor,
    pub(crate) input: Option<usize>,
    pub(crate) base: usize,
    pub(crate) selected: Range<usize>,
    pub(crate) reader_prefix: usize,
    pub(crate) physical_path: Vec<usize>,
    pub(crate) route: Vec<FieldProducerRoute>,
    pub(crate) produced: FieldProducerParseInput<'a>,
    pub(crate) completion_owner: bool,
    pub(crate) revision_frame: Option<usize>,
}
```

base is the actual synthetic-wrapper/event-range translation, not guessed equal text. The same concrete context serves the actual inline-control and revision constructor consumers. Reborrow it for a child read, updating actual ranges/path/route from that reader's events and selected slot. No borrower is stored in Field, receipt, work or output. Partial/None typed constructor outcomes retain existing Option/Result policy and drop the observer frame.

Selected CT_Sdt observed core in existing content_control.rs, with the old six-operand method retaining its exact signature as None entry to this substantive core:

```rust
pub(crate) fn from_raw_with_mapped_context_and_maps_observed(
    raw: &[u8], inherited: &[String], owner: SdtOwner,
    parent_facts: Option<&mut crate::document::ControlSourceCursor<'_>>,
    captured_map: Option<Arc<crate::document::WordSourceMap>>,
    source_maps: Option<&mut crate::text::WordBlockSourceMaps>,
    producer: Option<FieldProducerRead<'_>>,
) -> Option<Self>;
```

Its old raw admission/resource/typed-read body moves without order changes. Its nested private from_xml_with_prefixes_and_maps gains the same last optional producer operand, with its two actual internal callers passing the reborrowed producer or None. The CT_P adoption at text.rs:22205 passes the actual event-selected constructor context. Ordinary external CT_Sdt readers retain old wrappers/None. Existing nested content parser paths pass the same actual context to nested paragraph/control/revision adoption. No producer error changes a None into Some or Some into None.

Selected CT_Revision observed core in existing revision.rs:

```rust
pub(crate) fn from_raw_with_read_output_observed(
    raw_xml: Vec<u8>, word_prefixes: &[String], require_author: bool,
    input: Option<&crate::document::WordFieldInput>,
    output: Option<&mut crate::text::WordBlockSourceMaps>,
    producer: Option<FieldProducerRead<'_>>,
) -> crate::Result<Option<Self>>;
```

The old from_raw_with_read_output remains the actual compatibility entry with producer=None. Its substantive stage/parse/actual resource-failure checks move into the observed core unchanged. Private try_from_raw_with_read_output gains the same optional last operand. Its ordinary wrapper, observed core and existing normalization caller pass actual reborrow or None. Its existing accepted paragraph parsing receives producer only from the actual selected input. No constructor that lacks the physical parent is fabricated by parsing a numeric ID. Revision writer signatures need no new public argument: their existing &mut WordOperationWork transports the optional current recorder/route. The actual delegate enters/leaves the known Revision and Paragraph frames around the same old paragraph writer.

Extend private field_span_runs only by a final `producer: Option<&[FieldProducerBinding]>` argument, preserving its preceding seven actual operands and Result<Vec<CT_R>>. The production grouped assembly passes its completed actual binding slice, exact field cardinality/order. The existing invalid-fixture test passes None. Each existing FieldRunSpan assignment consumes the corresponding already transported constructor slot, without changing source maps/publication_owned or calling another field getter. A future additional caller must be listed and disposed before a build, not guessed by name.

The exact lower producer bridge/core signatures select actual output ownership:

```rust
fn detached_source_observed_in(
    &self, work: &mut WordOperationWork,
    recorder: Option<Arc<Mutex<FieldProducerRecorder>>>,
) -> Result<Option<(Vec<u8>, Option<usize>)>>;
fn materialize_field_span_observed(
    raw: &[u8], ranges: &[Range<usize>],
    producer: Option<(&Arc<Mutex<FieldProducerRecorder>>, usize)>,
) -> Result<(Vec<u8>, Option<usize>)>;
```

The latter is the substantive current ranges/materialize body, with real None legacy and Some observed consumers, not a second assembler. FieldSpanPart::materialize_source remains the old byte-returning compatibility method using None and the same body. No byte-result clone is introduced. detached_source_in's old method likewise preserves its signature/old Result by selecting None and moving the existing Vec result. New observed selection uses its actual work and Some, then performs all old remaining checks before returning complete metadata. Source replacement itself need not change any old signature because its selected raw half uses the actual retained constructor frame rather than its discarded emitted record.


## Cross-module route and read entry methods

The above constructor, node, route, recorder and read-context types are pub(crate) where their concrete types cross the text/content_control/revision seams. Their mutable internal fields remain private unless the listed concrete read context must pass them. They are not extra published API. Use these concrete work entry methods for actual current typed writer dispatch:

```rust
impl WordOperationWork {
    pub(crate) fn field_producer_route(
        &self, step: FieldProducerRoute,
    ) -> Option<FieldProducerFrameScope>;
    pub(crate) fn field_producer_control(
        &self, constructor_slot: Option<usize>,
    ) -> Option<FieldProducerFrameScope>;
}
impl FieldProducerConstructor {
    pub(crate) fn adopt_control(
        &mut self, input: Option<usize>, physical: Range<usize>,
        physical_path: Vec<usize>, current_route: Vec<FieldProducerRoute>,
        produced: FieldProducerParseInput<'_>,
    );
    pub(crate) fn transport_slot(
        &mut self, parent: &[FieldProducerRoute], removed: Range<usize>,
        produced_slots: usize,
    );
}
```

These scope objects retain actual previous route/frame depth and restore it on every old exit, without retaining a model borrow. An inactive work object returns None before allocation. Build the local route-to-node index from actual constructor records once, using owned route keys and their measured comparisons/copies. Do not re-walk every constructor node for every emission. The actual CT_P dispatcher at text.rs:30567/:30600/:30738 pushes its selected control/revision slot. The nested CT_Sdt dispatcher pushes Content and nested Control/Field/Revision segments at its actual child loops. The revision delegate pushes its real Paragraph step. The control scope records actual successful start/opening/end offsets from the active sink, with original constructor slot taken from this explicit route index. Missing lookup invalidates observation and grants no owner. The ordinary old writer still runs and owns its Result.

Only real mutation code calls transport_slot with its actual child interval and replacement count. Unchanged control/revision vectors retain their actual slots. Removed and newly authored controls do not inherit a source node. Reparse handback replaces the route index using exact recorded emitted-control bounds and consumed event positions. It does not assume the prior typed route survived parsing. Call sites bind input and output coordinate bases, including synthetic paragraph wrapper lengths, before any descriptor is published.


```rust
impl FieldProducerFrameScope {
    pub(crate) fn complete(&mut self);
}
```

complete observes the actual sink's successful length/current frame and actual opening boundary already recorded by that control scope. It validates the corresponding full frame or control occurrence, sets finished only on complete proof and never returns a new Oxml error. The old producer must already have succeeded. The next owning correlation boundary observes any pending failure. The explicit Frame/Route/Control distinction prevents an ordinary route guard from manufacturing a partial control or invalidating a successful emission merely because it produced no separate buffer.


## Proposed Q1369 immutable normalization handback

NONAUTHORITATIVE bounded successor to the Q1366 producer proposal. This closes independent pass1 D1's missing parser operand. It does not independently approve the policy, claim source/type correctness or alter any old Result. All other assessed producer parts remain exactly the prior proposal except the explicit necessary record/signature/caller replacements below. Preserve original27 literals, commands, caller censuses, old canonical policy, G/P/strict remainder, source/numerical rules and final riders.

### Complete observation supplied as data

A frame index remains only a recorder-local coordinate. It is not a parser operand which can supply an absent frame/control arena. Freeze ONE immutable completed observation for the actual normalized output, after that output and its producer frame have successfully completed. Pass its borrowed data into the actual reparse, with the owning Arc local to the caller. No recorder or recorder lock enters the parser.

Select these private text.rs types, pub(crate) only where nested construction context names them:

```rust
pub(crate) struct FieldProducerControlOrigin {
    input: Arc<FieldProducerInput>,
    original_path: Arc<[usize]>,
    original: Range<usize>,
    constructor_slot: usize,
}
pub(crate) struct FieldProducerCompletedObservation {
    output_len: usize,
    intervals: Vec<FieldProducerCompletedInterval>,
    controls: Vec<FieldProducerCompletedControl>,
}
pub(crate) struct FieldProducerCompletedInterval {
    output: Range<usize>,
    input: Option<Arc<FieldProducerInput>>,
    source: Range<usize>,
}
pub(crate) struct FieldProducerCompletedControl {
    output: Range<usize>,
    opening: Range<usize>,
    origin: Option<Arc<FieldProducerControlOrigin>>,
    source_opening: Vec<FieldProducerCompletedOpening>,
    generated_opening: Vec<Range<usize>>,
}
pub(crate) struct FieldProducerCompletedOpening {
    input: Arc<FieldProducerInput>,
    source: Range<usize>,
    output: Range<usize>,
}
#[derive(Clone, Copy)]
pub(crate) enum FieldProducerParseInput<'a> {
    Initial,
    Completed(&'a FieldProducerCompletedObservation),
    Incomplete,
}
```

The observation contains actual complete output coverage and actual emitted control overlays, with every original origin resolved to immutable input/path/range/constructor metadata. It contains no recorder-frame reference or source-table index requiring a separate inaccessible arena. Input/source coordinates are relative to that actual original input descriptor. All output/opening/generated ranges are relative to this completed normalized XML, before its existing synthetic paragraph wrapper. A generated interval has input=None and source=0..0. Every output byte belongs to exactly one ordered nonoverlapping coverage interval. Controls may nest but have distinct actual emitted full spans and openings. A generated typed control may have origin=None and cannot inherit a captured original control merely by equality.

Original control origins are immutable first-constructor metadata. Add `origin: Option<Arc<FieldProducerControlOrigin>>` to the private FieldProducerNode, populated at the real source adoption before the descriptor is sealed. Intern the same original input descriptor once in that constructor arena, sharing its Arc between origins. This copies the small actual input/path descriptor once, not XML, a Field, CT_Sdt or a whole receipt. A reparse carries the same direct original origin Arc from its completed overlay. It does not retain the prior completed observation, create a chain of prior constructors or mint a fresh original origin for generated output. All such metadata copies/Arcs are real measured work. This is provenance data only, with no Source/Some/WordSourceMap or numerical authority.

### Actual producer completion and freeze

Add this private recorder method and cache:

```rust
impl FieldProducerRecorder {
    fn completed_observation(
        &mut self, frame: usize,
    ) -> Option<Arc<FieldProducerCompletedObservation>>;
}
```

The recorder owns `completed_observations: BTreeMap<usize, Arc<FieldProducerCompletedObservation>>`. It accepts only the actual already completed frame for this writer result. Its first freeze resolves that frame's existing ordered pieces and retained/generated control overlays into the data above. Its own original-control provenance comes from the actual recorder constructor/control node, not Field identity, equal XML, current token spelling or a WordSourceMap. Partial coverage, unresolved required overlay, missing input descriptor, wrong origin range, overlap, overflow or an unfinished frame marks the observation pending and returns None. It never returns an Arc containing partial data. No new Oxml error replaces an old writer/parse Result.

Retain actual per-frame control membership when record_control issues its already required overlay. The freeze visits those lists and actual parent-frame slices, rather than searching every receipt control for every piece. Resolve a parent frame through its completed cached observation once where needed. Slice its ordered interval/overlay lists with advancing cursors. Checked child/output translation preserves duplicated selected intervals and distinct emitted controls. Validate the existing opening descriptors and carry their actual input descriptor Arcs. Do not copy an unresolved frame/input integer into the completed operand.

Frames are immutable after completion. Any later FieldXmlRecord splice/replacement produces a new descriptor frame with its existing parent relationship, rather than mutating a frozen observation under an old index. Two requests for the same completed frame share the cached Arc and copy no interval/control vectors again. Recursive frame resolution is an explicit bounded work stack with the existing acyclic older-frame invariant, not unbounded recursive locks. This metadata freeze introduces no XML scan, XML read, writer, full XML clone or whole FieldProducerReceipt clone.

The caller-side handoff at actual text.rs:7080-7106 is fixed:

1. Complete the old ordered_paragraph_mapped_xml_in call, retaining its actual xml, old output_map and the explicit producer frame handle from that same call. Preserve its old errors and all prior guards.
2. If observed, enter a short recorder lock, obtain completed_observation(actual_frame), and move the returned Option<Arc<_>> into a local. The lock guard goes out of scope before any old parse, source/registry operation, callback or recursive function. Missing/inconsistent completion sets pending and selects Incomplete. It never selects Initial.
3. Build the old actual WordFieldInput::produced exactly as before. End that old registry borrow as before. Keep the completed observation Arc local and immutable through the old parse. Reborrow it with as_deref, never borrow a recorder field through a live lock.
4. Invoke the exact observed parse with a fresh mutable constructor and Completed(&observation) when available. If observation is required but unavailable use Incomplete. On an old parse Err, drop both locals and return that exact error. No rebuilt constructor is installed.
5. After successful old parse and the existing source-identity retention/registry checks at text.rs:7120-7130, install only the rebuilt constructor whose provenance is complete. An incomplete constructor keeps pending/no binding under the existing owning disposition. Do not upgrade its old successful model Result into a new earlier error. Required supported positives still must supply complete proof before fixed credit.

The numerical output_map retains its old role and never supplies missing original-control provenance. Absence of an active observer preserves the existing parse compatibility route and old Results. The new completed operand is mandatory for an observed normalization reparse, even when there are zero original controls.

### Exact parser and nested context signatures

Replace the previously proposed constructor-plus-produced_frame signature in IMPLEMENTATION-SEAMS. The corrected concrete signature is:

```rust
fn parse_ordered_field_result_observed(
    raw: &[u8], prefixes: &[String],
    mapped: Option<&crate::document::WordFieldInput>,
    producer: Option<FieldProducerRead<'_>>,
) -> Result<CT_P>;
```

The old parse_ordered_field_result compatibility entry keeps its three operands and calls this core with producer=None. The two initial ordered constructors at text.rs:12110 and :12189 pass their real complete Initial contexts. The actual normalization caller at :7106 passes a complete Completed or Incomplete context as corrected by Q1371. No observed normalization call may pass Initial merely because a snapshot was missing. The old mandatory parser body, wrapper allocation/root events, optional WordFieldInput and errors remain unchanged.

Extend the already proposed concrete nested context:

```rust
pub(crate) struct FieldProducerRead<'a> {
    pub(crate) constructor: &'a mut FieldProducerConstructor,
    pub(crate) input: Option<usize>,
    pub(crate) base: usize,
    pub(crate) selected: Range<usize>,
    pub(crate) reader_prefix: usize,
    pub(crate) physical_path: Vec<usize>,
    pub(crate) route: Vec<FieldProducerRoute>,
    pub(crate) produced: FieldProducerParseInput<'a>,
    pub(crate) completion_owner: bool,
    pub(crate) revision_frame: Option<usize>,
}
```

The observed parser creates this context with a short reborrow of its mutable constructor and the same immutable completed observation reference. Nested CT_Sdt/CT_Revision observed readers pass reborrowed contexts carrying the same reference and their actual event base/parent route. The existing public/crate compatibility wrappers continue None, with no missing snapshot inferred as a Source input. No context or shared reference escapes the old parse call. Its constructor owns the eventual descriptor and direct original-origin Arcs, not a borrowed observation.

In top-level Completed normalization mode, require raw.len()==observation.output_len as a consistency check AFTER the actual producing call association. Q1371 explicitly distinguishes nested selected slices and carries their selected/base/reader-prefix bounds through the complete context. Do not require every nested raw slice to equal whole output length. That equality is not authority. The existing wrapper length and nested raw/event offsets translate each actual consumed control to a full normalized-output range. Look up that exact emitted span/opening in the immutable controls using its ordered index. Copy the direct origin Arc and actual source/opening provenance into that specific constructed typed node. Distinguish identical-looking/repeated controls by their consumed range and constructor route. Do not parse output again, search by XML text, assume old routes survived, or reinterpret an arbitrary record index as the missing data.

The mutable constructor tracks consumed overlay slots and final completeness. A typed constructor decline or mismatch preserves its actual old Option/Result but marks observation provenance incomplete. Initial mode records only its real input-constructor events as before. Incomplete mode creates no original binding. The final coordinated completion requires every selected required overlay to be accounted for exactly once, including the actual deferred semantic reads in Q1373. Intermediate physical reads may leave a deferred overlay unconsumed. Deliberate nested controls retain their own spans rather than consuming the parent's origin. Any missing/duplicate/ambiguous correspondence stays pending. The completed observation and indexes are immutable throughout that walk.

### Ownership, work and minimum new checks

No completed observation contains XML. The caller keeps its existing xml Vec as sole byte owner. The one local Arc outlives its borrowed parse input, and drops after old parse/identity-retention success or on error. The recorder cache lives only for the observed operation. The rebuilt ordered owner retains only direct immutable original constructor-origin metadata and actual rebuilt routes. It does not retain recorder locks, prior observation chains or another XML buffer. Old metadata Debug/equality exclusion, clone/restore and Source roles remain unchanged.

Measure actual distinct-frame freeze builds, cache lookups/Arc shares, traversed piece/interval/overlay entries, copied ranges/path/input metadata, origin/index/consumption entries and source-opening bytes. Add no counters justified by the desired result. For J actual consulted piece/slice entries, A produced coverage intervals, C transported control/opening entries, H copied metadata bytes and V cache/index visits, report J/A/C/H/V at the actual loops. Do not claim global linear work in original input across arbitrarily many full emissions. Every distinct actual emitted/frozen frame pays its own sparse metadata, and cached repeat requests pay only lookup/Arc work. No scan of an entire receipt per frame, repeated whole-receipt snapshot or control-by-every-byte quadratic join is selected. Ordered indexes/cursors or bounded logarithmic span lookup are measured explicitly.

Retain the prior planned materialization-plus-normalization positive and add only the deciding assertions needed for this handoff: the completed operand contains its actual emitted control span, direct original occurrence and generated/source opening metadata, and the rebuilt constructor binds that occurrence on actual consumed output. Confirm repeated equal-looking controls remain distinct. A second request for the same completed frame shares one immutable snapshot and performs no new interval/control-vector copying, using actual counters and Arc association as a storage check only. Exercise missing/wrong completed observation as a private negative after a genuine positive, preserving the old parser Result and later pending policy. Source preflight must show the lexical lock scope ends before parsing. No new test hook, arbitrary global last-frame state, public API or speculative external case is required.

All original27 literals, commands and caller censuses remain byte-exact. Actual source remains fcc/6a6830 with no applied product patch, compile or runtime here. This is a private handoff correction within the previously disclosed lower files, with no further public API expansion. All prior clean producer clauses and full final obligations remain. Different independent affected assessment and Root adoption precede code. The following adoption entry completes this exact handoff.

### Actual constructor adoption entry

The existing proposed adoption call must receive the mode, not rely on an ambient parser cursor. Its corrected private signature is:

```rust
impl FieldProducerConstructor {
    pub(crate) fn adopt_control(
        &mut self, input: Option<usize>, physical: Range<usize>,
        physical_path: Vec<usize>, current_route: Vec<FieldProducerRoute>,
        produced: FieldProducerParseInput<'_>,
    );
}
```

Every actual construction context passes its produced operand. In Initial, physical is the actual initial reader range with its known input base. In Completed, physical is the current consumed normalized-output range after the existing wrapper/base correction, and original geometry comes ONLY from the matching completed overlay origin. The original path cannot be copied from the new reader path. In Incomplete, no original origin is installed. A new node's current_route still comes from its actual typed adoption in every mode.

The constructor builder keeps one transient completed_consumed: Option<Vec<bool>> for that actual completed operand, initialized once at the observed parser entry to its actual control count. Nested reads reborrow the same builder and cannot reset it. Each matched complete overlay consumes its own bit exactly once. The successful normalization coordinator validates required coverage only after its existing conditional semantic identity continuation and old identity/registry success, as specified by Q1373. Immediate and nested reads cannot end its transient bookkeeping. Initial roots without this continuation retain their original completion boundary. The final descriptor contains only direct origin/routes, with no temporary continuation history. The consumed vector is not retained as history on an immutable Field. Missing/duplicate/declined required consumption sets pending only, after preserving the old parser Result. Compatibility/Initial readers allocate no completed-consumption vector. This is the actual shared adoption implementation used by paragraph, control and revision observed cores, not a separate fallback parser.


END bounded successor.


## Proposed Q1371 one complete read carrier

NONAUTHORITATIVE bounded successor after independent affected pass2 D1, report559ed70b. The producer, immutable completed observation, cache, unlocked parse, original-origin Arcs and old Result/pending rules remain as previously assessed. This correction replaces contradictory constructor-only root carriers throughout the actual read chain. No new public API/file/semantic control or implementation is supplied. All27 literals, commands, old censuses and unaffected policies/final riders remain byte-exact.

### One context from caller through actual adoption

Use the EXISTING concrete FieldProducerRead as the only active construction carrier. The exact private shapes are:

```rust
pub(crate) struct FieldProducerRead<'a> {
    pub(crate) constructor: &'a mut FieldProducerConstructor,
    pub(crate) input: Option<usize>,
    pub(crate) base: usize,
    pub(crate) selected: Range<usize>,
    pub(crate) reader_prefix: usize,
    pub(crate) physical_path: Vec<usize>,
    pub(crate) route: Vec<FieldProducerRoute>,
    pub(crate) produced: FieldProducerParseInput<'a>,
    pub(crate) completion_owner: bool,
    pub(crate) revision_frame: Option<usize>,
}
#[derive(Default)]
pub(crate) struct WordParagraphReadOutput<'a> {
    pub(crate) source_facts: Option<&'a mut crate::revision::RevisionSourceFacts>,
    pub(crate) extra_maps: Option<&'a mut WordExtraSourceMaps>,
    pub(crate) text_facts: Option<&'a mut WordParagraphTextFacts>,
    pub(crate) nested_maps: Option<&'a mut WordBlockSourceMaps>,
    pub(crate) ordinary: Option<&'a mut Vec<crate::document::WordOrdinaryFact>>,
    pub(crate) producer: Option<FieldProducerRead<'a>>,
}
fn parse_ordered_field_result_observed(
    raw: &[u8], prefixes: &[String],
    mapped: Option<&crate::document::WordFieldInput>,
    producer: Option<FieldProducerRead<'_>>,
) -> Result<CT_P>;
```

This replaces BOTH the constructor-only WordParagraphReadOutput.producer and the previous split producer/mode ordered-parser operands. There is no extra hidden mode in a builder, registry, WordFieldInput or global state. None is the actual legacy compatibility path. Some carries its actual mutable builder, source-mode discriminant and immutable completed data through every substantive reader. No active Completed or Incomplete context is rebuilt as Initial at a helper boundary.

The optional input index is Some only for Initial and is the actual input descriptor returned by that initial constructor's real registration. Completed/Incomplete use None, never a fabricated zero input index. Completed original input/owner/path/range come solely from the matched immutable overlay. All mode-dependent adoption accesses are explicit. A missing Initial input invalidates observation and supplies no original binding. It does not replace the old constructor Result.

### Caller ownership, modes and bitmap

The normalization caller at text.rs:7080-7106 first completes the actual writer, freezes the exact completed observation under a short recorder lock, and releases that guard before registry/parse calls. It owns the Arc local through the old parse and identity-retention checks. It constructs one FieldProducerRead with constructor=&mut rebuilt, input=None, base=0, selected=0..actual_output_len, reader_prefix=0, its actual root route/path, completion_owner=true and Completed(observation.as_ref()). Missing observed completion selects Some with Incomplete. It never falls back to None or Initial to conceal a missing observation.

The initial ordered constructors at text.rs:12110 and :12189 construct Initial contexts with Some(actual_registered_input), the actual selected result-range base in that input, reader_prefix=0 and completion_owner=true. No scalar or equal XML invents that input registration. The compatibility parse_ordered_field_result three-operand entry passes None to the observed core. No caller changes the old mapped operand or obtains Source from this provenance context.

Only an active outer completion_owner initializes or finalizes the one completed_consumed bitmap. Completed allocates it once at this root call's actual control count. Initial has no completed bitmap. Incomplete has no original bindings. Every nested reborrow shares the SAME mutable constructor and carries completion_owner=false. It must neither reset/take/finalize the parent's bitmap nor install a separate immutable descriptor early. For normalization the caller owns completion across the old parse AND conditional semantic identity continuation. Q1373 below moves validation and temporary-state retirement after all old identity/registry success. Initial constructors without that continuation retain their existing outer completion boundary. On old Err it drops the partial builder and returns that exact Err. There is no saved borrowed context on a model or a retained observation chain.

### Both actual ordered-parser branches reach the same root carrier

Keep the old synthetic paragraph XML/root read and prefix_bytes/closing lengths. For the mapped branch preserve the actual mapped.with_shell and cursor creation, including their old Results, then call CT_P::from_xml_with_read_output DIRECTLY with the same reader/prefix/root and Some(&mut cursor). Its old output fields remain source_facts=None, extra_maps=None, text_facts=None, nested_maps=None and ordinary=None, plus producer=the reborrowed full context.

For the unmapped branch call that SAME substantive core directly with control_facts=None and the same old None output fields, plus the full context. The old from_xml_with_revision_facts and from_xml_with_prefixes_and_root adapters merely construct the None output and are not used for an active observed root. Their compatibility signatures/bodies remain exact with producer=None. Do not pass the active context into a wrapper that silently resets it.

At root entry text.rs:22022-22029 destructure `mut producer` from WordParagraphReadOutput alongside existing fields. Retain it in that actual invocation. Its control/revision/nested Field calls use short exclusive reborrows, ending each before the next event or old fallible operation. The body does not reconstruct a context from constructor alone. The actual adoption at :22205 receives the full mode, observation and geometry via its selected observed CT_Sdt core. No observer consumes another XML event.

### Exact reader coordinate contract

selected is this reader's actual nonsynthetic payload interval in the active original input (Initial) or completed normalized output (Completed). base equals selected.start and reader_prefix separately names generated leading bytes. The constructor/old capture operation supplies selected, never a later text lookup. The top normalized root uses0..output_len. An initial result uses its actual registered input result_bounds. Reborrows continuing one Reader retain that Reader's selected interval. A new raw child Reader gets its actual captured child interval. base is the offset of this reader's nonsynthetic payload in that same input/output. reader_prefix is the number of synthetic leading bytes in this exact reader buffer. An actual event range r translates only by:

```text
start = base + checked_sub(r.start, reader_prefix)
end   = base + checked_sub(r.end, reader_prefix)
```

Use checked operations and require translated event bounds to lie in selected and actual input/output bounds. A child_reader derives base=selected.start and checks its actual parent selection before exposing the child context. The ordered parser's synthetic root sets reader_prefix=the actual prefix_bytes, keeping the caller's base. Completed root base=0. A nested copied raw control/revision buffer starts at its translated parent event start and has reader_prefix=0. A descendant read continuing the SAME Reader keeps its same base/reader_prefix. Do not add the child start twice.

The revision content helper's real raw[content_start..content_end] synthetic paragraph uses base=the translated actual content start and reader_prefix=its actual opening.len(), including alias-dependent openings in the semantic helper. Only a top-level completed normalization whose completion_owner=true and base=0 requires raw.len()==completed.output_len. A recursive Field/result/control reader receives an actual selected subrange of that SAME observation, so it requires checked base..base+raw.len() to equal its actual selected parent interval within completed.output_len, not whole-output length equality. Nested simple result_bounds and revision content bounds supply that real interval before adding their synthetic wrapper. No later helper can reset base to zero to make the check pass. Empty/unsupported owners retain the old constructor path and do not mint original nodes. No negative offset is hidden in usize, and a prefix length is not added as if it were source bytes.

The context's explicit private reborrow operations are:

```rust
impl FieldProducerRead<'_> {
    fn reborrow(&mut self) -> FieldProducerRead<'_>;
    fn child_reader(
        &mut self, selected: Range<usize>, reader_prefix: usize,
        physical_path: Vec<usize>, route: Vec<FieldProducerRoute>,
    ) -> FieldProducerRead<'_>;
    fn input_range(&self, local: Range<usize>) -> Option<Range<usize>>;
}
```

They preserve produced and input, reborrow the same constructor and set completion_owner=false. They copy only the already required bounded path/route metadata, which is measured. They copy no observation vector, XML, receipt or model. Exact actual event/adoption routes, not tag/id/equal XML, choose child ownership. A failed translation marks the constructor pending and follows the same old parse Result with Incomplete provenance, never a guessed range.

### Recursive carrier and substantive helper inventory

The active chain is explicit at every relevant stage:

| Actual stage | Carrier and disposition |
|---|---|
| Completed normalized writer result | One cached immutable observation Arc owned by normalized_from_plan after actual writer completion, with lock released |
| Observed ordered parser entry | Option<FieldProducerRead>, actual Initial/Completed/Incomplete, complete descriptor data accessible through its reference |
| Root CT_P::from_xml_with_read_output | WordParagraphReadOutput.producer=Some(reborrow), same old mapped/unmapped cursor and other outputs |
| CT_P direct control | Full short child context to from_raw_with_mapped_context_and_maps_observed, actual captured event range/base and selected Control route |
| CT_P revision | Same full context to from_raw_with_read_output_observed and its private try core. No default Initial wrapper |
| CT_Sdt private from_xml_with_prefixes_and_maps | Forward its actual optional context into parse_content, with same reader base |
| CT_Sdt parse_content | Reborrow into the actual modeled child, nested observed CT_Sdt or observed CT_Revision. Preserve old owner.owns grammar and raw retention |
| append_modeled_content_child paragraph | WordParagraphReadOutput.producer receives that full child context, not Default None. Empty paragraph has no child adoption and keeps its existing empty-root path |
| Revision parse_revision_content_with_facts | Full context through the real synthetic paragraph helper to its WordParagraphReadOutput at revision.rs:2135 |
| Active semantic revision paragraph helper | Q1373 continues the actual mode through identity retention and its conditional physical-content semantic read, with parser-recorded revision geometry. Only genuinely unobserved compatibility calls remain None |
| Nested simple/complex Field constructors | Preserve active mode/context through their actual substantive parser/projection, including their ordered-result recursive parse. Do not mint Initial for a Field parsed from completed output |
| Control adoption | Same builder, exact translated event span and explicit mode. Completed matches immutable overlay and consumes exactly its bit. No new bitmap or observation lookup |
| Final successful root | The normalization coordinator retains the one bitmap through immediate AND deferred old adoptions and validates only after old identity/registry success. Initial roots without a continuation retain their original completion boundary |

The necessary internal signature changes are below. They are data-transport corrections in already disclosed files, not new public methods or parsers. Existing compatibility wrappers keep signatures and pass None to their substantive observed cores. New/extended private cores perform the SAME actual old parsing work once.

- Add `producer: Option<FieldProducerRead<'_>>` as the final operand of existing CT_Sdt private parse_content and append_modeled_content_child. Their actual call sites are content_control.rs:2640, :3722 and :3819. Existing initial/active callers pass their full reborrow. None callers remain None. Nested CT_Sdt and revision raw branches at :3740 onward call their already proposed observed cores with the context.
- Add the same final operand to revision.rs private parse_revision_content_with_facts at :2104 and its one production caller :770. For active semantic projection use a substantive observed core of parse_accepted_revision_content with its existing three operands plus this context, preserving the old three-operand compatibility entry at :2021. Caller :891 is active when reached by the Q1373 observed identity continuation. Caller :1410 is active during an observed revision refresh and uses its actual newly produced frame under Q1373. Only genuinely unobserved invocations pass None. Do not eagerly select either semantic read during the physical reader.
- Add the same final optional context to private parse_simple_field_with_summary and parse_simple_field_body, preserving their first five operands and old Result/register ordering. Existing parse_simple_field compatibility entry stays three operands and passes None. CT_P's actual nested simple-field branch at text.rs:22434 passes its child context. Its two ordered-result recursive calls carry that mode with the actual result-slice base, not a newly invented Initial. Existing direct/unobserved/test uses remain None.
- Extend the existing private ComplexFieldProjection with `producer: Option<FieldProducerRead<'a>>`. Its actual production initializers at text.rs:15270, :16205 and :22737 either carry the active full reborrow into that actual nested projection or explicitly None. Its destructuring in complete-result geometry/publication and project_complex_fields preserves the same context, never consumes/recreates a constructor-only sink. Original source/grouped Field bindings retain the already specified actual assembly transcript transport. Completed parsing cannot turn those output bytes into new original authority.
- content_control.rs parse_inline_run_with_property gains the same final optional context because its actual fldSimple branch at :3170 constructs a Field. That branch and append_modeled_content_child's fldSimple branch at :3408 call a concrete parse_simple_field_observed(raw, prefixes, mapped, producer) -> Result<Option<Field>> core. The old three-operand parse_simple_field wrapper calls this same substantive core with None, preserving summary registration and its actual old mapped operand, including the explicit None at :3170. Regular raw r parsing is terminal for this construction provenance: CT_R::from_xml_with_property_observation does not construct Field/control owners, and the real complex-Field grouping happens later in ComplexFieldProjection. Its raw-run/cursor/property/text operations therefore keep their old signatures and need no artificial producer operand. The active context stays with the containing paragraph/projection, not a fabricated CT_R owner.

All of these routes carry one existing concrete context, not a new registry or WordBlockSourceMaps mode. Block children rejected by SdtOwner::Inline remain their old raw retention with no invented typed adoption. No unrelated table/body/comment/note reader acquires an active context from None. The active Field inline-control grammar is exhaustive here: SdtOwner::Inline.owns at content_control.rs:1262 admits r/fldSimple and revision wrappers, while nested sdt is the same inline owner. Paragraph/table/row/cell children outside that grammar are retained raw. They do not become active typed readers by this correction. The unrelated body/table/comment/note/placeholder initializers therefore stay None.

### Exact adoption signature and legacy initializers

The adoption entry takes the OPTIONAL Initial input explicitly:

```rust
impl FieldProducerConstructor {
    pub(crate) fn adopt_control(
        &mut self, input: Option<usize>, physical: Range<usize>,
        physical_path: Vec<usize>, current_route: Vec<FieldProducerRoute>,
        produced: FieldProducerParseInput<'_>,
    );
}
```

The actual root/nested read caller passes its translated range and carried produced value. Initial requires Some(actual input). Completed ignores no missing arena: it accesses the actual immutable observation and direct origin Arc. Incomplete supplies no original origin. One shared builder bitmap handles all nested adopted controls, while each actual emitted occurrence has its own consumed slot. The constructor remains nonescaping until the old top-level Result and old identity checks succeed.

Every WordParagraphReadOutput literal is accounted for in ROOT-CARRIER-CENSUS.json. Its actual existing sites are text.rs:17957,21788,21858,22012, content_control.rs:3254, revision.rs:2135, document.rs:14913, table.rs:3736, comments.rs:314, footnotes.rs:325 and placeholder.rs:3012, plus declaration/destructuring at text.rs:15381/:22029. Existing exhaustive legacy literals add producer:None. Existing `..Default::default()` sites stay None unless they are the specific active recursive paragraph calls identified above. Compatibility adapters do not forward active data accidentally. The two active nested paragraph literals must explicitly set producer=Some(the actual reborrow), even though Default would compile.

Comments/footnotes/placeholder require no product change if their existing Default literals already supply None. They are inventory coverage, not additional allowed semantic files. The already disclosed document.rs/table.rs mechanical None scope remains conditional on exhaustive literals. No public CT_P/CT_R/CT_Sdt/CT_Revision method changes, no new observation API and no additional file is selected.

### Error, lifetime, work and qualification preservation

Both observed root branches execute the same old admission/wrapper/cursor/root/core parse and nested operations, retaining every old Option/Result, source-map Some/None and numerical guard. Moving only from a compatibility adapter to its actual common core does not skip a guard. A legacy None never becomes Completed and missing required Completed data never becomes Initial. Observer problems remain pending without earlier Oxml errors. No recorder lock, mutable observation or model borrow is held across parsing.

Context ownership is precise: the caller owns Arc data and a fresh mutable builder, the ordered parser owns its root context while passing short reborrows, the root read loop owns its received reborrow for that one call, and every nested helper owns only its temporary context. All borrows end on that old function return/error. Only immutable direct original-origin Arcs and rebuilt route facts enter a sealed descriptor, after old successful source identity/registry work. The snapshot cache, exact overlay matching, generated-origin exclusion and no-history/no-XML-copy contract remain unchanged.

Charge actual optional-context path/route copies, base/range checks and existing index/bitmap visits under the previously specified work controls. This correction adds no new XML event, scan, writer, getter, snapshot-vector copy, Source construction, numerical allowance or public semantic test case. Retain the existing actual materialization-plus-normalization positive with mapped and unmapped branches and nested controls, plus its already required private wrong/missing observation and cache checks. Source preflight must prove the entire mode-bearing caller inventory, not only the endpoint type. All27/commands/censuses and all prior Source/G/P/error/final criteria remain. Different affected review and Root adoption precede code. The following generated-node rule completes the same carrier contract.


### Generated node storage and terminal actions

The private FieldProducerNode.input is Option<usize> for the same truthful reason as the carried input. A generated/incomplete typed node has input=None and origin=None. Completed source-owned adoption registers the actual immutable overlay input descriptor into this builder and stores its real returned local index with the direct original origin Arc. It never stores zero as a generated source. Its actual current reader route/range remains available as generated geometry.

The public FieldProducerControl original-source overlay type remains unchanged: only source-owned occurrences with a real input are published there. The private completed observation can still record emitted generated controls with origin=None for exact constructor consumption and exclusion from original binding. Complete byte coverage records their actual generated bytes. No new public API field or generated-origin authority is introduced.

Each control/Field/nested reparse event is consumed by one actual adoption path. A helper using the same reader does not consume the parent overlay twice. A helper parsing a captured raw child uses its rebased context and its own exact child span, with the shared bitmap still owned by the outer root. Nested ordered Field parsers use completion_owner=false and do not validate/take the root bitmap on return. A true separately requested producer normalization has its own completed output/context and its own root builder, never borrowed bitmap state from an unrelated earlier operation.


The following inline-projection link completes the same recursive chain.


### Actual inline complex projection link

The inline-control path does not jump directly from parse_content to ComplexFieldProjection. Forward the same optional context through existing content_control.rs::project_complete_inline_fields at3518 and its actual parse_content caller at3888, then through text.rs::inline_field_paragraph_from_facts at15088 into the initializer at15270. Add only that final optional FieldProducerRead operand to these existing private/crate helpers. The other existing inline_field_paragraph_from_facts caller at content_control.rs:1776 is the inactive direct projection compatibility caller and passes None. No second constructor/serializer is introduced.

The parse_content call already owns physical_source, source_origin and physical_spans. Its context translation uses those ACTUAL reader slice boundaries: the physical_source slice begins at the recorded source_origin, and each existing physical_span is relative to it. The inline projection context therefore rebases to that same recorded selected slice and zero synthetic prefix. It does not treat a component index, copied Vec or equal XML as the parent interval. Its existing grouped source transcript subsequently carries the same mode/origin while moving source controls into complete Fields.

An active complete-result publication takes a short context reborrow through ComplexFieldProjection, preserving the root consumption owner and bitmap. Pure read-only geometry qualification does not consume a control a second time. The actual constructor/adoption or transferred existing constructor token consumes it once. No source proof arises from the earlier geometry result. The separate later compatibility projection has no active completed observation and retains None.

END bounded full-chain correction.


## Proposed Q1373 deferred semantic continuation

NONAUTHORITATIVE bounded successor. DRAFT for different affected review. Independent pass3 D1, report5c018d47, corrects the earlier classification of revision.rs:891. This appendix and the reconciled Q1369/Q1371 blocks supersede only premature completion and inactive-call prescriptions. All previously clean producer, immutable observation, cache, short lock, direct original origin, sink, Source, budget and old Result mechanisms remain. No source implementation, API compilation, supported-positive execution or self-approval is supplied.

### Actual old continuation and its conditional position

In the frozen worker text.rs:7106 first parses the actual emitted normalized bytes. The ordered revision branch at revision.rs:770 calls the physical source-facts reader, which deliberately leaves fldSimple deferred at text.rs:22416. It returns semantic_fields_pending, not a promise that a semantic Field/control was constructed. The old identity phase at text.rs:7120 calls retain_ordered_field_source_identities_in. Its accepted-path comparison at:12339 conditionally reaches prepare_semantic_paragraph_projection at:12348. That traversal calls physical_content_paragraph_mut at revision.rs:1849, whose existing condition at:883 reaches parse_accepted_revision_content at:891. This is an active part of observed normalization. The physical reader must not perform that old conditional operation early.

A second actual producer is revision.rs::refresh_accepted_content_in at:1285. Its real emit closure chooses paragraph_content_mapped_in or ordered_paragraph_xml_in at:1324, constructs updated from the existing old raw prefix, actual emitted paragraph bytes and old raw suffix at:1378, reads that updated revision at:1396, conditionally parses semantic content at:1410 and then retains old identities at:1420/:1426. A scoped flag is a Source-map choice, not the new observer enable flag. Both branches carry an active producer only when the existing work has that actual producer recorder. Do not blanket-classify :1410 as None.

### One coordinated root lifetime

For observed normalized_from_plan keep a local immutable observation Arc, mutable rebuilt constructor and complete root FieldProducerRead across both calls. Begin the one completed-consumption arena once after successful old writer completion and frozen observation acquisition. Release the recorder mutex before any old read, origin-registry operation or callback. Call parse_ordered_field_result_observed with root.reborrow(), never moving the coordinator's final ownership into its temporary parse context. Root and recursive reader reborrows all have completion_owner=false for this coordinated case.

At the exact old :7120 position call the observed identity core below with another short reborrow. Keep the old parsed-path comparison, optional conditional semantic traversal, all old identity comparisons, source-fact alias synchronization and registry registration in their existing order. No new provenance consistency result may beat an old parser, identity or registry error. The coordinator validates/ends its bitmap and seals provenance only after the old :7130 register_result succeeds. Old Err drops all local construction/continuation state and returns that exact Err. No observer lock or borrowed context escapes on either path.

An Initial Field constructor which has no old identity continuation still completes at its original root return. An independent ordinary compatibility read allocates no completed bitmap. Initial, Completed and Incomplete retain their exact meanings. A missing required observation does not turn into Initial or None. An incomplete observer preserves the old successful model Result and remains pending without an original binding, with no supported-positive credit.

The analogous observed revision refresh owns a separate local root only for its actual new updated output frame, through :1396, the existing :1410 condition, :1420/:1426 and :1435 alias synchronization. It seals after those old successes and before the existing final assignment. It neither steals the containing parent's bitmap nor resets it. The containing writer later consumes this real successful refreshed revision's direct constructor binding through its actual already selected writer route. The local refreshed model never retains the completed observation or mutable coordinator.

### Parser-recorded deferred geometry, not a model lookup proof

Use a small transient continuation inventory in the existing mutable FieldProducerConstructor. It is not a global registry, source map or persistent model field. The actual immediate reader supplies a record for every successful typed revision adoption in an active owned Field/control paragraph route. Its actual parent adoption index and actual captured raw range are recorded while those parser locals are live, before the revision is pushed into its containing vector. It is not registered from author, time, tag, revision id, old accepted path, equal XML or a later model scan.

The concrete private records are:

```rust
struct FieldProducerDeferredRevision {
    route: Vec<FieldProducerRoute>,
    raw: Range<usize>,
    input: Option<usize>,
    physical_path: Vec<usize>,
    nodes: Range<usize>,
    generation: usize,
}
struct FieldProducerContinuation {
    revisions: Vec<FieldProducerDeferredRevision>,
    by_route: BTreeMap<Vec<FieldProducerRoute>, usize>,
    consumed_owner: Vec<Option<usize>>,
    replacement: Vec<Range<usize>>,
}
```

FieldProducerConstructor has continuation:Option<FieldProducerContinuation>. Existing FieldProducerRoute derives the ordinary private ordering needed by the map. Route records are only current actual construction routes within this one coordinated parser, never original-origin authority. `raw` is the translated actual entire revision event span in the active original input or completed normalized output. `nodes` is the actual append-only constructor-node interval created while that successful physical revision reader ran. Nested intervals can be nested, with actual begin/end indices recorded by those calls. `generation` is the actual local successful read ordinal, not a revision identity. The continuation stores no XML, model reference, receipt copy, observation vector, prior operation, Source or new input allowance. Completed observation data remain exclusively in the caller-owned immutable Arc and are passed as the existing produced operand.

At the CT_P revision push and the inline CT_Sdt revision pushes, the already active full context records the actual new Revision(index) route after the old successful constructor and before its push. Inside a revision's source-facts paragraph the Paragraph route uses the real content slice and same parent's context. Nested active revisions register the same way. A semantic replacement read records a new generation for the actual newly constructed occurrence and replaces its route index only on its successful typed adoption. No old record from another generation or root is accepted as the continuation for this current model occurrence.

The semantic walker enumerates the current vector indices it already traverses and supplies that actual construction route to the continuation lookup. A route key locates a frame which was already authenticated by this parser's actual event/call and adoption. It does not prove original identity itself. The old accepted-run paths are used only by the unchanged semantic identity test. No source geometry is copied from previous's paths or from the source id later rebound by retain_field_source_identity.

A missing, duplicate, stale-generation, out-of-selected-range or ambiguous required frame marks provenance pending and carries Incomplete through the SAME old operation. It does not skip the old semantic parse, change the public Result, substitute None, synthesize bounds or count a supported positive. Every required positive must have a genuine complete frame. A legacy unobserved compatibility operation has None from its entry and stays None.

### Exact callable continuation

Keep the old crate/public entry signatures as compatibility entries. Move their unchanged substantive bodies into these concrete observed cores, adding only the final optional full context. No trait, generic, callback framework, new public method or new file is selected.

```rust
pub(crate) fn retain_ordered_field_source_identities_in_observed(
    previous: &CT_P, current: &mut CT_P,
    origins: Option<&Arc<Mutex<FieldOriginRegistry>>>,
    producer: Option<FieldProducerRead<'_>>,
) -> Result<()>;
pub(crate) fn prepare_semantic_paragraph_projection_observed(
    value: &mut CT_P, producer: Option<FieldProducerRead<'_>>,
) -> Result<()>;
impl CT_Revision {
    pub(crate) fn physical_content_paragraph_mut_observed(
        &mut self, producer: Option<FieldProducerRead<'_>>,
    ) -> Result<Option<&mut CT_P>>;
}
fn parse_accepted_revision_content_observed(
    raw_xml: &[u8], word_prefixes: &[String],
    input: Option<&WordFieldInput>,
    producer: Option<FieldProducerRead<'_>>,
) -> Result<CT_P>;
```

Existing retain_ordered_field_source_identities_in(previous,current,origins), retain_ordered_field_source_identities(previous,current), prepare_semantic_paragraph_projection(value), public physical_content_paragraph_mut() and parse_accepted_revision_content(raw,prefixes,input) retain their old signatures and supply None to the same substantive cores. Their ordinary callers get no implicit observer. The actual observed normalized_from_plan invocation bypasses those None entries. An observed revision refresh likewise calls the observed identity core regardless of scoped, preserving its old origins Some/None operand. The public physical getter remains unchanged for Native/layout/tests.

Private prepare_semantic_control_projection, prepare_semantic_run_projection, prepare_semantic_table_projection, prepare_semantic_row_projection, prepare_semantic_cell_projection and prepare_semantic_body_projection gain a final Option<FieldProducerRead<'_>> operand. Their preceding actual operands and crate::Result<()> stay unchanged. Every actual recursive call is listed in CONTINUATION-CALLERS.json. The observed paragraph walk uses actual Revision(i) and Control(i) indices. The observed control walk uses actual ControlRevision(i) represented by the existing Revision(i) component under that Control route, and actual Content(i) children. It forwards the actual recorded frame and reborrow into a revision's old physical getter. It recursively forwards that SAME actual paragraph/control context after the getter, since the returned paragraph is the actual semantic read result of that specific frame. No getter is called twice to obtain context.

A full context's selected range for physical_content_paragraph_mut_observed is the actual entire raw revision frame. If its existing kind gate returns None, it still returns None. If the existing condition is false, it returns the existing paragraph with no new parse or overlay consumption. If true, preserve its existing read_context weak-registry upgrade and actual produced WordFieldInput construction, then pass both that existing input and the full context into the semantic core at the existing :891 position. Clear read_context and semantic_fields_pending only where the old body does so after successful parse. Returning &mut CT_P retains no producer borrow and its lifetime is solely the original self borrow. The local full context reborrow ends before the caller recurses with the still-live coordinator.

### Concrete local inventory operations

Add only revision_frame:Option<usize> to the existing private FieldProducerRead. All original/immediate/root contexts initialize None. A continuation context sets Some only from this actual builder's successful recorded occurrence. Reborrow/child_reader preserve the actual field only while selecting that same revision frame. A nested new capture resets it until that actual nested adoption records its own frame. Reconcile every repeated FieldProducerRead shape in the component files below.

```rust
impl FieldProducerRead<'_> {
    fn record_revision(
        &mut self, route: Vec<FieldProducerRoute>, raw: Range<usize>,
        physical_path: Vec<usize>, nodes: Range<usize>,
    ) -> Option<usize>;
    fn revision_continuation(
        &mut self, route: &[FieldProducerRoute], raw_len: usize,
    ) -> FieldProducerRead<'_>;
    fn begin_reprojection(&mut self);
    fn end_reprojection(&mut self);
}
```

record_revision appends only the actual successful current adoption frame described above, returns its actual index and does not report a new Oxml error. revision_continuation performs the indexed current-route/generation/range check, sets revision_frame and returns the same mode/observation with selected/base bound to its actual raw range and reader_prefix=0. On a failed required check it returns the explicit Incomplete provenance context, with no original binding and pending builder, while the old semantic operation still runs. It never returns legacy None to hide an active missing record. begin_reprojection selects the actual recorded frame's nodes interval only when the old physical getter condition is true. end_reprojection pops it after that old parse succeeds. A failed old parse drops the entire outer builder, so no rollback copies are needed.

The observed try revision core records its node start before its old physical parse and actual end after success. Its caller's actual typed push completes the route/raw adoption record. The observed revision refresh has a standalone actual root Revision route: its successful try core supplies this root record before the old conditional :1410 semantic read. No artificial parent CT_P is constructed to acquire it. A nested semantic parse uses only the continuation frame supplied by its actual caller. No public revision field, context pointer, persistent model ordinal or independent TLS is added.

The coordinator owns actual begin/finish on FieldProducerConstructor through its root context, with no new public signature:

```rust
impl FieldProducerConstructor {
    fn begin_completed(&mut self, observation: &FieldProducerCompletedObservation);
    fn finish_completed(&mut self);
}
```

begin_completed sizes the one bitmap/owner vector and continuation inventory once for this already qualified producing call, never from a nested helper. finish_completed checks pending state/required coverage, compacts once and drops transient state after the old success frontier. It does not return an earlier Result or synthesize missing provenance. Initial constructors use their actual input metadata and final completeness without a completed bitmap.

### Revision raw to semantic paragraph coordinates

At the existing parse_accepted_revision_content core preserve revision_content_bounds(raw_xml), its root event/prefix binding, namespace choice, variable opening.len(), admission over the same three pieces, mapped.slice(...).with_shell(...), checked byte length, buffer construction, old root read and cursor creation in exact order. These old calls own content_start/content_end and the actual alias-dependent opening. No earlier boundary scan is added to prepare the continuation.

For an actual raw frame R, require its old selected input payload length to match raw_xml.len() only as a post-association consistency check. The semantic payload interval is checked R.start+content_start .. R.start+content_end. Its context base is that real content start, selected is that same interval and reader_prefix is the actual opening.len(). Events in the generated wrapper are not original bytes. Call CT_P::from_xml_with_read_output directly with the exact old prefix/root/cursor arguments, old source_facts=None and all other old None outputs, plus Some of this context. Then call prepare_semantic_paragraph_projection_observed at the existing :2100 position with the same rebased semantic paragraph context. This recursive call is part of the old semantic operation, not a new eager pass. At return, the outer semantic walker retains its old traversal order and may revisit already materialized nodes without parsing/consuming them again.

The physical source-facts helper at :2104 retains its actual fixed opening length5/closing6 correction, separately from this variable semantic wrapper. Never use one helper's prefix length for the other. The snapshot's full output equality is checked only for the true complete root. Every child is bounded by its real selected frame, not forced to match the whole output or reset to base0.

### Exactly one adoption, including replacement of a physical view

Some physical-read typed controls were already adopted before the semantic view replaces that paragraph. They must not appear as two original owners and cannot simply consume a second bitmap bit. Other deferred controls were not constructed until this old semantic read. Distinguish both with actual construction receipts.

The continuation's consumed_owner is a transient actual overlay-slot-to-current-node index, sized once alongside the existing completed_consumed vector. Before the existing condition-selected semantic parse, push only the recorded physical frame's nodes interval onto replacement. This is two indices from the actual prior read, not a clone or scan of its nodes. The new observed semantic parser consumes an unconsumed overlay in the usual way. For an already consumed overlay, exact output span/opening association still must match the immutable observation. Its actual previous consumed_owner must lie inside this precise replaced physical-read interval. Only then transfer the binding to the actual newly constructed node, retire the superseded node and leave that same bit set. No second source occurrence or authority is created. A repeated output occurrence has a different immutable overlay slot and follows its own bit.

A consumed overlay owned outside that actual replaced interval is a duplicate contradiction and stays pending, never a successful transfer. A nested semantic replacement uses its own newly recorded physical interval, not the ancestor interval by guess. On semantic Err preserve the old Err and drop the coordinated builder. On success pop that one replacement scope and keep the actual new current generation. No model/ref clone or old identity comparison supplies the transfer witness. Initial mode transfers its actual recorded input/path node association analogously but allocates no completed overlay bitmap. Incomplete publishes no source-owned binding.

At final successful coordinated completion retire transient deferred records/indexes and compact superseded control nodes in one measured pass before immutable descriptor publication. Add a private superseded:bool to the mutable control-node build record, initialized false and set only by the exact successful replacement transfer. This flag and its consumed-owner node indices belong to the mutable build phase, not the immutable published origin. A control-node array index is not the separately recorded Field binding slot. Preserve actual Field slots and their constructor route associations. No immutable FieldProducerBinding is installed against an unsealed builder or temporary control-node index. Build the final current route-to-control index during that one pass and seal only current nodes. Actual Field binding installation uses its already recorded actual Field slot/route, not a later XML/model identity search. No already published immutable descriptor is edited or renumbered. Do not retain dead generations, consumed-owner arrays, replacement stack or completed snapshots on an immutable Field. Do not copy a whole receipt per revision. Bound and charge new frame/path copies, BTreeMap operations, consumed-owner storage, checks and compaction. Work is in addition to the actual existing parse/semantic traversal, never a free model scan or an unproved quadratic replay.

### Full caller and scope reconciliation

| Actual caller or stage | Required disposition |
|---|---|
| text.rs:7106 and:7120 | One coordinator, immediate observed parse followed by old condition-preserving observed identity core, finish after old registry success |
| text.rs:12329 compatibility wrapper | None, no observed normalizer is routed through it |
| text.rs:12348 conditional semantic preparation | Same full mode/observation plus actual current parser route, no eager call when old paths already agree |
| revision.rs:1849/1894 physical getter calls | Observed private getter with actual recorded child revision frame when their entry is active, otherwise true legacy None |
| revision.rs:891 semantic parse | Active iff actual caller carries that frame and the existing condition selects this operation, not blanket inactive |
| revision.rs:1410 conditional refresh parse | Observed iff actual refresh work recorder is active, using that actual newly emitted updated frame, otherwise None |
| revision.rs:1420/1426 identity retention | Observed core with the exact old scoped Some/origins or unscoped None, never infer observer enablement from scoped |
| revision.rs:2100 nested semantic projection | Same actual rebased paragraph context, one temporary root arena and no new finalization |
| text.rs:6963 cached-result owner projection | Its later independent compatibility/layout projection is None. Any normalization it calls has already completed its OWN observed coordinator. No stale context escapes from it |
| text.rs:18808 and other public physical getter callers | Existing unobserved helpers/layout/tests retain None, with no old retry loop or swallowed-Err example used as provenance |
| retain_field_source_identity recursion at text.rs:12462/12474/12488 | Existing fact/slot/registry comparisons and already materialized field access only. No eager cached-child parse is added. Its actual parsed_cached_child_runs is a stored slice filter, not a hidden new reader |
| synchronize_source_fact_aliases at revision.rs:1196 | Old alias/slot/raw consistency and actual construction-alias transport only, no new parse, origin lookup or receipt inferred from XML equality |

The recursive semantic helper has a wider legacy traversal than the owned inline Field/control reader. It also visits run drawings/alternate drawings, shape text/text bodies and their body/table/row/cell children. Keep that old traversal and old Results. Those branches do not receive an invented active Field owner frame: the existing immediate raw-run path is terminal for the selected constructor observer, and retained drawing raw XML is serializer authority (text.rs:10715 and drawing.rs:1919). There is no active producer entry through CT_R into drawing/text-box readers in this unchanged owned-control contract. The old prepare_semantic_run_projection therefore passes None down those actual drawing body/text calls, even when its containing paragraph has an active context. Table/body descendants reached only there retain None. Inline-control owner grammar retains unrelated block children raw as already specified in Q1371. This is explicit opaque/raw compatibility coverage, not permission to drop a required owned control overlay.

Any immutable observation purporting to require a source-owned typed Field/control under a branch with no actual producer transport is incomplete and cannot earn positive credit. It must return to Root for ordinary bounded contract disposition rather than be reclassified generated, silently dropped or accepted from equal bytes. The original protected opaque remainder remains byte-exact independently, with no drawing-source API/file expansion selected. This condition does not narrow any original supported acceptance or authorize a valid-input refusal.

### Actual revision refresh frame acquisition

At refresh_accepted_content_in retain the actual successful paragraph emission's already selected producer frame through the existing emit closure's return. Extend that private tuple only with Option<usize> for its ACTUAL recorder frame, not a last-frame getter. The scoped and unscoped emit branches both return their actual observed frame when enabled. Before/after the existing updated.extend_from_slice calls, record the known retained original prefix and suffix and actual produced paragraph segment into a completed frame for that exact updated buffer. Reuse the original revision's actual constructor association and existing recorder piece/Child geometry, not template read_context or WordSourceMap as producer authority. An authored/unbound original revision contributes generated prefix/suffix, never fake original ingress.

Freeze that exact completed updated frame under the same short-lock rule AFTER all old emission/capacity checks and old updated construction. Release the guard before :1396. A fresh local rebuilt coordinator uses Completed only for a complete immutable frame, otherwise Incomplete. The observed try_from_raw core gets that root context, and the old :1410 condition then calls the semantic core with its actual root raw frame. Retain this context through the old identity and alias checks, then seal and install only direct immutable constructor binding for that actual refreshed revision. Forward this binding into the actual containing writer route via the existing producer transport, without renewing work allowance. No field/revision getter, writer replay, Source construction, extra XML parse or ref clone obtains the frame.

The actual refresh_accepted_content_in calls at revision.rs:1022, :1070, :1167 and ordinary wrapper :1282 preserve all existing operands, old Results and conditional invocation. No new public signature is selected. Their existing WordOperationWork carries the already disclosed optional recorder. Snapshot acquisition is conditional on that actual recorder, not the existence of an arbitrary Source map or test TLS. Its frame is not reused as the containing paragraph's final frame.

### Preservation and verification limits

All27 original literal controls, exact commands, caller/discriminator payloads and accepted semantic/final riders remain unchanged. Strengthen the existing mandatory nested revision/materialization/normalization positive with the actual conditional deferred-read receipt, generation/coordinate and final exactly-once adoption assertions. It must show old physical deferral, the real old conditional identity read, complete source-owned rebuilt origin and no premature finalization. Add only the necessary private wrong/stale frame or transfer-outside-replaced-span checks alongside the existing missing/wrong observation negatives. They preserve old Results and later pending disposition. No new public semantic fixture label or source prototype is supplied by this packet.

A meaningful compiled sensitivity that omits only the active deferred continuation must fail that actual producer/source assertion after the real positive's setup/admission and old calls. A compile failure, generic pending result or unsupported fixture is no kill. Restore exact source and earn the existing affected GREEN. Source preflight must inspect every current active caller and compatibility initializer plus both normalizer coordinator endings. All original Source/resource/RSS, installed Native/Python/CLI, Word/schema/hash49/seven samples/package/WASM/SemVer and final sprint gates remain. Independent different affected assessment and Root adoption precede code.

END bounded normal author successor.


## Root complete Q1366 producer and Q1373 continuation adoption

Root adopts the complete producer amendment, precise prior-clause reconciliation and deferred semantic continuation after different affected full-chain contract pass4 17f36f8435721a173441d0c9b6b4e59ddb2d083cee75ca7a2c1aaa8dfd7a3359 reaches zero defects, smells and nitpicks. The reviewed current mechanism supersedes only the explicitly named old prescriptions, preserving the entire acceptance inventory. Actual producer/source observation includes the immediate and conditionally deferred identity phases and actual refresh before final completion. No runtime, positive receipt, Source allowance, LOCAL or final qualification follows design adoption.

Actual worker source remains comparison fcc88369 and properties6a6830. Product implementation waits for a conflict-free comparison.rs lease after F406. All original controls, source/initializer preflight, measured work, implementation and independent working microscope, HLD, installed/native/Word/schema/hash/resource and final gates remain mandatory. The sole plan stays approved, with actual story running and incomplete.


# Proposed F387 actual construction-slot late handoff

NONAUTHORITATIVE bounded contract amendment. Normal source author proposal after Root identified the allowed shared single-assignment candidate. No representation change below is applied. Current approved f1eb contract, full30790071 adoption and independent17f36 review remain authoritative. Root and a different independent reviewer must adopt this amendment before implementation. This proposal does not stop independent read/producer/property work and requests no user decision.

## Actual constraint

Frozen lower text.rs beforeimage clone_with_children2556 copies all old Field slots and any optional immutable producer Arc. An absent optional binding cloned before completion stays absent in that clone even if the originating Field receives Some later. Existing physical revision source facts create actual construction aliases: lower revision.rs81 push_revision clones revisions, and text.rs12355 retains parser revision paragraph Arcs before the old identity loop. Lower revision.rs1196 synchronize_source_fact_aliases restores canonical/legacy aliases through shared paragraph Arcs. These are real construction paths, not matching text. FieldOriginRegistry at text.rs2833 holds source/metadata maps rather than mutable model Fields, so it cannot later install a binding into every model alias.

The approved contract requires the root builder to survive immediate and deferred semantic adoptions, then complete only after old identity and registry success. At that frontier a direct optional immutable Field binding cannot update aliases created earlier. Rewalking/mutating their shared CT_P through Arc::make_mut solely for new metadata can clone the whole model, violating the explicit no-extra-CT_P/Field-clone restriction. Existing ordered_paragraph_mut at revision.rs955 also changes read_context and pending edit flags, so it is not a metadata-only installation alternative. Initial sealing before old global success or storing a mutable builder on a Field violates the other side of the contract. No such workaround is implemented.

These citations refer to the exact beforeimages under BEFORE/crates/rdocx-oxml/src, bound in BEFORE.json. The constraint is source-derived. No actual new semantic or runtime failure is claimed.

## Selected minimum representation

Use one private standard-library single-assignment holder for each actual containing-reader constructor arena, shared by its explicitly recorded Field slots. This is the smallest version of Root's holder recommendation: the approved arena may serve several Fields, and a single atomic final handoff avoids partially publishing several independent holders. It is not a global holder, a model lookup or a per-XML/value cache. Independent actual parser arenas never share it. Existing Field clones share only their already installed immutable slot token.

Change the PRIVATE binding representation to:

```rust
struct FieldProducerBinding {
    constructor: Arc<std::sync::OnceLock<Arc<FieldProducerConstructor>>>,
    field_slot: usize,
}
```

While this holder is empty, this record is only an actual construction-slot token. It grants NO original origin, complete receipt, Source role or positive qualification. The selected parser/adoption installs that token before any existing successful construction alias can clone the Field. The actual slot is recorded at its existing typed construction, not derived later from Field identity, tag, ID, bytes or a getter. Field::parsed by itself still cannot manufacture completeness from raw/source_id. Authored and unsupported unbound constructors remain None. The token and every holder field are excluded from old Debug and PartialEq, and existing Clone shares the token Arc with no extra model walk.

The mutable constructor owns a private optional completion-holder Arc only DURING construction. Its active full read context and actual slot registry use that holder when installing tokens at actual successful Field adoptions. The holder stores no builder, model, XML, observation, generation, pending error or mutable source data. It is empty until the coordinator's actual final successful frontier.

At actual completion, keep this exact order:

1. Finish every old immediate/conditionally deferred parse, source identity and registry Result in its original order. No holder publication occurs earlier.
2. Validate actual required consumption, transfer scopes and slot membership. Compact superseded nodes and drop all continuation/bitmap/generation/paragraph-frame data as already required.
3. TAKE the completion-holder Arc out of the mutable constructor BEFORE wrapping that final constructor in Arc. The immutable constructor therefore retains no holder or token arena. This is mandatory to avoid constructor -> holder -> constructor cycles.
4. Seal the immutable constructor once, then call this actual holder's set(final_constructor_arc) exactly once. This one handoff makes all previously constructed slot tokens observe the same finalized descriptor simultaneously. It requires no scan of old models, extra CT_P/Field clone, new reader or binding getter call.
5. Drop the local holder and old mutable state. Existing models retain only their immutable slot tokens plus the holder's final immutable descriptor. No observer history is retained.

The initial constructor coordinator performs the corresponding handoff only after its own old outer Result and registration success. The normalization coordinator does so after its already specified full continuation and old identity/registry success. Revision refresh uses its own actual emitted-output frame and fresh arena/holder, and publishes only after all old refresh/alias success. A later operation never resets or reuses the old holder for a new constructor. Actual Field-source replacement moves or invalidates only that model's token using the existing selected producer, never clears a holder shared with a held old model.

If old work returns Err, drop the still-empty holder and candidate exactly as before. If observation validation stays incomplete despite an old Ok, leave the holder empty and retain the existing pending-correlation disposition after the whole old pipeline. Required supported27 cases must nevertheless produce a complete real final descriptor before fixed credit. This is not permission to narrow their domain or turn arbitrary successful old operations into refusal.

The observed bridge reads this actual private holder once through get. None means the actual slot remains unbound/pending, not an invented PhysicalFallback or another Source. A present immutable constructor supplies the existing field_slot, actual origin Arcs and recipe. No search by pointer/XML, global registry, TLS or source identity supplies the descriptor. OnceLock is not another numerical allowance, quota or Source capability.

## Exactly-once and atomicity facts

There is one coordinator and one private set site per actual arena. Ordinary users cannot access the private holder or constructor. The Field parser cannot publish its newly built model before its old Result returns. The existing source registry stores source/metadata maps, not these mutable Field models. A clone made by old construction shares the same actual token but cannot populate it. Thus normal single-assignment is not a multi-writer protocol.

A defensive failed second set leaves the first descriptor unchanged and never becomes an earlier Oxml error or overwrites a valid held model. A new producing call MUST allocate a fresh arena/holder, so an already-filled old holder cannot be used as a second-success witness. Any detected duplicate or wrong-arena completion is pending/correlation failure, not positive provenance. Exact setters and paths must be source-preflighted before execution.

## Real memory and work

Let A be actual containing-reader constructor arenas, F actual Field slots in them and C actual old Field clones. Added live storage includes A Arc/OnceLock holders, F immutable slot-token records and the active builder's actual slot registration metadata, in addition to the already approved constructor/control/path/recipe data. Each token owns an arena-holder Arc. Existing old clones add an Arc increment on the same token, not another holder or a copied constructor. Final immutable descriptors retain no completion-holder Arc, so the representation is acyclic.

Measure actual holder allocations/bytes, slot registrations/token allocations/bytes, clone Arc copies, get attempts, final set attempts/successes and actual transient slot-list capacity at their real sites. Completion visits only the actual recorded metadata slots needed for validation and performs one set per arena. There is no post-success model search. Arc/OnceLock atomics, path/route metadata, compaction and old source operations remain real work, without a numerical allowance/refund or new limit. Do not report zero merely because no receipt ultimately qualifies. Keep the full existing Source/resource/RSS/timing contracts.

## Decisive controls and qualification

Strengthen the EXISTING mandatory nested materialization-plus-normalization positive, rather than inventing a replacement fixture. It must really reach the old deferred semantic identity read. Before global completion both canonical and old construction aliases have empty tokens and cannot produce a complete observation. After all old identity/registry success, their actual shared holder yields the same immutable descriptor with each real Field slot unchanged. Require the real original controls, repeated occurrences and final byte/destination assertions already specified. No private token-only fixture can replace this positive.

Add bounded subchecks to the same existing lower carriers:

- A genuine late old identity/registry error leaves the new candidate token empty and preserves its exact original error/held receiver. Do not mock an arbitrary error or populate a holder before the failing old call.
- Actual Field cloning before completion shares the same empty slot token and later sees its single real completion. A separately parsed equal-byte input has another arena/holder and cannot complete the first. Equality itself supplies no provenance.
- Actual refreshed/normalized output uses a fresh holder, preserving an earlier held descriptor and current source association. Old constructor/mode None remains None and no output-map Some is forged.
- A repeated finalization does not replace the earlier immutable descriptor. A wrong-arena or missing final handoff stays pending with the old Result unchanged. A compiled omission of only final set must fail the genuine completed-origin assertion after all actual setup and old semantic work, not through compile/setup/terminal error.
- Weak references prove final descriptor/holder release after all actual Field clones drop, with no builder/observation/cycle retained. Actual counters distinguish arenas, slots and old clones and include unsuccessful attempts.

All original27/A1-A12, old actual Results/7/44/Q195/Q1305/N194/Q1329, clone/Debug/error/pending semantics, G/P/source/strict remainder and all final riders remain unchanged. This is a private handoff ownership amendment, not a new public API, Source, file/module/trait or feature flag. No implementation of this holder or strict qualification is supplied. Different independent assessment and Root adoption are required before applying it.


## Root adoption of the late-binding ownership amendment

Different independent contract pass1 reports0 defects,0 smells and0 nitpicks at7664cf6796564a4bcad60b3cc91a65a0a2daec023ecf63709d37f264fec31fae. Root adopts the exact appended amendmentc808c7bf with one private single-assignment holder per actual containing-reader arena and real Field slots. No early origin, partial multi-holder publication, model clone or later identity search substitutes for successful global completion. All original old Result order, construction alias transport, real A/F/C work and decisive controls remain mandatory. This approves the bounded representation for normal lower implementation only. It supplies no implementation, runtime, Native27, LOCAL or final acceptance credit. The plan remains approved.


## Q-S961-INT-1428, intermediate lower check must use finalized holder and stable APIs

Actual checkpoint2 all-targets check exits101 with three concrete compilation causes: one remaining direct constructor field_inputs access bypasses the completed holder, a properties node mutation overlaps an existing borrowed parent_local, and six cfg(test) LocalKey Cell update calls require an unstable API on pinned1.97.1. Root adopts reading the finalized holder, narrowing the borrow without changing old parse/error order, and the existing stable with/get/set counter idiom. Preserve all failed compiler receipts and exact before/after source authentication. No test body ran and no semantic RED, Native27 or LOCAL is earned. Resume normal lower-only remediation and the unfinished producer chain, without suppression or upper-source edits. The approved semantic contract is unchanged.


## Q-S961-INT-1435, ordinary paragraph complex ingress needs explicit ownership and cost closure

Actual constructor investigation finds that ordinary CT_P readers are called with no external producer, while complex Fields are assembled after the event loop and after earlier control/revision aliases can exist. A late new arena cannot update those aliases. Root requests a source-addressed bounded clarification of any actual containing-reader arena, initial input bounds/registration and real per-reader cost including zero-Field paragraphs. Preserve existing None wrappers, unrelated semantic/drawing routes, old Result/resource order and no new ScopedSource authority. Do not apply a new ingress representation until different contract assessment and Root adoption. Continue independent approved producer/recipe work with this frontier explicit.


## Q-S961-INT-1437, observed table routes must preserve their actual incoming producer context

Independent Q1435 ingress contract pass1 finds that replacing ordinary calls alone leaves actual SDT/table/row/cell continuations without the shared parent mode, coordinates, holder and consumed bitmap. Root adopts complete source-addressed transitive handoff closure through existing substantive readers and writers, preserving legacy inactive entries and old Results. No fresh Initial arena below an actual Observed context is allowed. Keep the ingress amendment unapplied until different revised contract assessment and explicit adoption.

## Q-S961-INT-1438, fragment wrappers cannot infer ordinary provenance for synthetic inputs

The same independent pass identifies existing Field-cache, comment projection and annotation probe callers of from_xml_fragment. Promoting that wrapper globally would grant origin to synthetic roles. Root adopts explicit actual caller classification and uniformly inactive legacy fragment/consumed paths, with separate substantive ordinary initial entry and exact directed positives/exclusions. Preserve every original required public/standalone criterion or justify a genuine unsupported recipe correction explicitly, without silently narrowing coverage. No new Source authority, public API or quota follows this registration. Revised proposal2 requires different full contract closure.


## Q-S961-INT-1441, ordinary related factories need actual initial-origin disposition

Independent ingress contract pass2 closes the earlier transitive and synthetic-wrapper defects but finds that real footnote/endnote, ordinary comment and header/footer paragraph readers still enter inactive contexts after removal of the simple None fallback. Root adopts a complete actual ordinary-factory census and precise initial/observed/inactive disposition, preserving related-story A8, normalization, all27/A1-A12 and genuine standalone criteria without assuming every compatibility wrapper is synthetic. Escalate this repeated design closure to the actual f401 author and f405 independent reviewer under integrator ownership. Keep new ingress unapplied until revised full contract closure and explicit adoption, with all real per-reader costs and old errors retained. Independent approved producer/recipe work continues.


# Q1435 ingress revision3, complete factory routing

NONAUTHORITATIVE replacement for proposals1/2, preserving both immutable packets. Two affected contract passes found routing gaps. Root escalated this third image to a complete factory/caller census and different reviewer f405. No earlier clean sub-scope substitutes for this pass. No ordinary ingress change is applied. The exact current canonical plan is pinned in SOURCE-PINS.json and remains the full unchanged prefix. This is the bounded proposal split, not full author END. All original27/A1-A12, old Result/resource/namespace/Source rules and final riders remain.

## Decisions replacing the affected proposal1 clauses

Keep the substantive initial paragraph/control entries and real A cost, including F0. Close transitive table routing through actual parser operands. Withdraw the proposed promotion of ALL existing standalone and consumed-opening wrappers. They remain uniformly inactive, for both ordinary and synthetic callers. Genuine initial positives use the actual ordinary document/story factories. No caller infers provenance from equal input values or a public wrapper name. This does not waive their existing read/preserve/error contract or make an unbound constructor qualified.

Use one private block-reader operand in existing text.rs:

```rust
pub(crate) enum FieldProducerIngress<'a> {
    Inactive,
    Initial,
    Observed(FieldProducerRead<'a>),
}
```

These are three actual routes: legacy semantic/drawing reads, ordinary document/story construction, and the existing initial/completed/incomplete containing context. This is a parser operand, not a Source role, model provenance/history field, numerical credit or test flag. Initial carries no origin or arena. It asks a named actual paragraph/control constructor to create its arena at that read. Observed always preserves its exact incoming mode/holder/bitmap/input and coordinates. Inactive never creates an arena. No Source map decides the variant.

## Exact transitive migration

1. Document CT_Body private from_xml_with_read_output at document14879 gains one final FieldProducerIngress operand. Its existing compatibility caller from_xml_with_property_output at14868 passes Inactive, preserving the public consumed body and drawing until-reader route. The ordinary CT_Document constructor call at15417 passes Initial. The ordinary document/story paragraph branch14908 uses the new substantive CT_P initial entry ONLY for Initial. Inactive calls the old generic core with producer=None. Observed supplies a reborrowed context with actual body-content route and physical event ordinal, without any new arena. Initial table children14944 forward Initial, rather than prematurely allocating one paragraph arena. Initial direct controls14998 use the initial CT_Sdt entry.

2. The three existing table/row/cell seven-operand functions at table3679,4136,4683 remain compatibility entries selecting Inactive. Each old body moves into a concrete observed core with the SAME seven operands followed by FieldProducerIngress. Name that substantive core from_xml_with_prefixes_and_owner_bindings_at_depth_and_maps_observed on CT_Tc, CT_Row and CT_Tbl. No public signature changes.

3. Cell nested table3778, row cell4196 and table row4745 forward the actual variant. In Observed they create only a short reborrow, retaining the same reader coordinate base/prefix and parent consumption state. In Initial they forward Initial without an arena. Inactive stays Inactive. Existing checked table reader4552 and compatibility calls3668/4125/4672 remain Inactive. Their admission, root-retention and resource Results are unchanged.

4. At cell paragraph3731, Initial selects the substantive CT_P initial entry and owns one actual paragraph arena. Observed passes the reborrowed Some to the existing CT_P read core. Inactive passes None to that core. Thus a dropped Some cannot silently renew as Initial. Cell/row/table direct controls3820/4238/4786 select the initial CT_Sdt entry only for Initial. Observed calls the existing observed control core with the actual context. Inactive keeps the legacy None wrapper.

5. Active CT_Sdt table/row/cell branches at content_control3377/3410/3438 pass Observed when they already hold Some, and Inactive when they hold None. They NEVER select Initial from None. Their direct paragraph3313 follows the same rule. The new explicit initial CT_Sdt entry used by the ordinary factories already supplies Initial Some for the whole captured raw root, so nested block paragraphs/tables share that arena. No second local arena is allocated below it.

6. Root table/control/paragraph event loops append actual physical element ordinals before descending. Table rows use typed Row(index), row cells Cell(index), cell content Content(index), and SDT content Content(index) routes. Add private Table, Row(usize), Cell(usize) route steps and use Paragraph at each real paragraph boundary consistently in read and actual writer dispatch. These logical steps are distinct from physical child ordinals, which count every actual Start/Empty child including properties and opaque siblings. Read/writer table/row/cell loops carry the same real route through the existing WordOperationWork. Source coordinates are not guessed from typed indices.

The same-reader table handoffs keep the parent's input, base and reader_prefix. A captured-root handoff uses the existing exact capture producer geometry and selected bounds, including any generated gaps, not an assumed contiguous byte base. Initial/Completed/Incomplete are propagated without conversion. The existing deferred revision continuation and one parent bitmap are reused. Some table grammar is real: content_control3377/3410/3438 and table3778/4196/4745 are actual typed branches. This proposal makes no claim that an inline Field result admits a block table merely because SdtOwner::Body does.

## Exact inactive fragment and Field-call routing

Leave CT_P::from_xml_fragment, from_xml_fragment_admitted and from_xml_fragment_with_properties uniformly inactive. Do not change the shared final reader call to the initial entry. The same applies to from_xml_with_word_input, from_xml_with_revision_facts and from_xml_with_prefixes_and_root compatibility paths. This preserves drawing/semantic and consumed-opening roles without a new source-origin branch. Public XML parsing still performs exactly the same admission and namespace/error checks.

The current worker's four production fragment calls are text8520 Field cache validation,8596 checked cached-comment parsing,20305 comment_projection_paragraph and21157 marker-removal annotation projection. Every one retains the inactive public fragment path, including models returned for later semantic work. Their expected namespace, cached values, model/error and held-state assertions stay. Document8374 uses the inactive property fragment companion as before. Related-story initial factories are explicitly migrated below, rather than using this inactive companion. Upper field and every other existing fragment caller remain unchanged because the wrapper itself remains inactive. CALLERS.json records the finite lower source census.

Also remove the intermediate automatic fresh-arena fallback from parse_simple_field_with_summary_observed when its incoming producer is None. None means no new origin all the way through descendants. Keep old parse_simple_field and parse_simple_field_with_summary compatibility entries inactive. The actual ordinary document/story initial entries supply Some to those same substantive parsing bodies. Initial Field constructors reserve their actual slot before old aliases, and install the token only after successful typed construction. Existing lower positive controls currently using the private standalone parser must instead use the genuine ordinary document constructor with the SAME literal Field payload. Strengthen that real positive with token/recipe assertions. It is not replaced by a fabricated hook or a private arena-only positive.

Synthetic parse_ordered_field_result None stays inactive. Both actual initial Field-result reads must receive their actual Some from the selected ordinary construction, while actual normalized and refreshed reads keep Completed/Incomplete. No lower wrapper renews an absent mode. Missing observation is still pending only after the unchanged old pipeline, never an earlier new parsing error.

## Arena, bounds and ordering retained

The CT_P initial entry remains substantive and takes the old five operands. It is selected only by the Initial branch above. Root Start/End positions determine its exact containing paragraph interval. Record actual successful draft adoptions and slot reservations before aliases, but publish no provisional Input. Private InitialParagraph draft mode establishes no origin until the final actual bounds and whole old read/complex assembly/identity/registry/root-retention success. Promote only those recorded successful draft slots, never an Incomplete or inactive node. Then take the holder out, seal once and set once. Err/None drops empty tokens with the original Result.

The initial CT_Sdt entry uses its actual captured raw0..len and existing Initial mode. Complete only after the old observed constructor succeeds, including its current resource and source-map publication checks. It retains all child Some contexts through the transitive table chain. No new typed parse or whole-model clone occurs. Generic control wrappers keep None.

Inputs name the actual containing reader owner and its exact byte region. They are not the selected Field raw buffer by default. The approved Native join must bind them to its already proved containing owner/Field occurrence and current source geometry. Existing source-copy/capture and actual component-transcript obligations are not relaxed. No numeric base addition, equal XML, pointer or lone ordinal becomes origin authority. This proposal does not declare that existing upper frozen code implements the new association.

## Work, scope and directed controls

A counts each actual named paragraph/control initial arena, even F0. For an ordinary table with two F0 paragraphs under Initial, A=2. For one initial block control containing that table, its children receive Observed and A=1 for the control, with no renewed paragraph arenas. For an existing Completed/Incomplete parent, added initial A=0 through all table/row/cell descendants. Inactive synthetic fragment, drawing and semantic routes allocate no new initial arena. Existing ordinary empty-root bypass remains A0. Count real allocation payload/capacity, draft event/path/input/slot visits, Arc/holder operations, clones and failed attempts, separately from old Source reads/work. No quota/allowance changes.

Add real initial document/body-control/table/cell Field cases with an earlier revision/control alias, opaque/properties siblings and nonzero offsets. Observe one shared holder and exact bounds/routes. Produce an actual block-control/table/cell XML output through the existing typed writer, then reparse that real output with Completed and with Incomplete. Require the same parent bitmap, no new initial arenas, actual complete origin in the supported case and no renewed origin in the incomplete case. Do not pretend this establishes a new inline Field-table grammar.

Add genuine document initial positive beside actual Field cache validation, checked-comment, comment-projection and annotation-probe calls. Their returned/reached descendant Fields must have no newly originating tokens. Preserve every old literal/result. A default source-policy no-op is not proof of reaching them.

A sensitivity dropping only the observed row-to-cell or cell-to-paragraph handoff must fail the real child-origin/consumption assertion after successful old support premises. A separate omission of the named ordinary initial entry must fail the real document positive. Restore exact source and earn affected GREEN. No compile/setup failure, arbitrary Err or private token-only pass is a kill or positive.

Implementation scope after adoption is the existing four lower files plus document.rs, table.rs, footnotes.rs, comments.rs and header_footer.rs only for these exact parser operands/routes/ordinary entry selections and required real lower tests. drawing.rs is read-only and its existing inactive route stays unchanged. No upper/source/provider/HLD changes follow. No new public API, Source capability, flag, module, file, numerical allowance or model provenance field is introduced. The private enum is the actual parser operation state, not a hidden Source selector. All full Native27, actual OLD/FIXED, complete lower chain, independent source/working reviews, strict/static, installed and final riders remain required.


## Q1441 complete ordinary factory closure

Prior pass2 f83623d2 closed the table and synthetic-fragment defects but found three actual related-story factories omitted. Those omissions were defects, not final-only debt. This successor retains every rev2 mechanism and adds the actual missing calls. Removing the intermediate simple-parser None fallback is authorized only together with ALL ordinary factory selections below. No partial application may silently narrow A8, normalization2134, the27 controls or A1-A12.

The production factory matrix is:

| Actual factory | Exact new operand and entry | Parent bounds, modes and aliases |
| --- | --- | --- |
| Main document CT_Document -> CT_Body, document15417 ->14908 | Body ingress Initial. Paragraph selects CT_P initial entry | Actual p opening/closing region, one local empty holder, actual slot tokens before existing aliases, set only after old full p read/assembly/registry/root-retention success |
| Ordinary body tables, document14944 -> table rows/cells | Initial forwards through the three substantive table cores to each actual paragraph/control constructor | No speculative table arena. Each initial paragraph owns its real arena. Source/read maps do not choose Initial |
| Body/cell/row/table controls, document14998 and table3820/4238/4786 | Initial selects the substantive CT_Sdt initial entry | Exact captured control raw0..len. Its Some reborrow flows through nested tables/rows/cells/paragraphs and revisions, with one holder and no renewal |
| Footnotes AND endnotes, footnotes parse_footnote_content320 | Replace the direct generic CT_P read call with the SAME five-operand CT_P initial entry | Both actual root kinds share this function. Keep the current note ID/type/root/prefix and admission checks before p parsing, same controls and outputs, p bounds from this live reader, separate arena per actual Start p |
| Comments, comments parse_comment309 | Same initial CT_P entry, same existing ReadOutput fields | Preserve comment_attributes and paraId/w14 checks before parsing and pending maps/paragraph order afterward. No author/date values enter evidence |
| Headers AND footers, header_footer276 | Replace only the from_xml_with_revision_facts call with initial CT_P entry using equivalent ReadOutput: source_facts=None, controls=Some existing controls, other outputs None | Same actual p root, prefixes and reader. Preserve root declaration/attribute/watermark parsing, root kind, extra raw children and positions. Both kinds use the same ordinary factory |
| Ordinary Empty p in each factory | Existing from_empty_root call, unchanged | No descendants or Field aliases exist. A0, no invented arena or origin |
| Incoming Observed Initial/Completed/Incomplete under any control/table chain | Existing observed cores and exact reborrows, NEVER an initial entry | Same parent arena/holder/input/base/prefix and bitmap through every typed route and deferred revision phase. Incomplete is monotone and cannot renew |

Footnotes320, comments309 and header_footer276 are current pinned source lines. They are direct factories, not CT_Body delegates. The earlier assumption that all stories reused the body reader was wrong. Headers/footers share their parser, and both note kinds share parse_footnote_content. These facts are static source facts, not fresh runtime qualification.

Each related factory currently models paragraph children. Other children retain their existing skip/raw behavior. This amendment does not turn a raw table/control preserved outside a related story paragraph into a newly typed Field. A table/control ALREADY typed below an observed SDT uses the full Some chain specified above. No unsupported grammar is claimed positive.

## Full inactive and incoming-context census disposition

COMPLETE-LOWER-CALLERS.json records every matching lower-file occurrence, including declarations and tests, without hiding any caller behind an assumed test cutoff. SOURCE-PINS and BEFORE bind all ten relevant files. The production classes below exhaust the real ingress choices:

- Ordinary document body uses Initial only at the CT_Document call. CT_Body compatibility/property/until wrappers remain Inactive. drawing.rs1966 calls that compatibility until-reader, so drawing/semantic body parsing does not inherit the document's Initial marker. No XML tag/end-name comparison selects Initial.
- Ordinary footnotes/endnotes/comments/header/footer direct paragraph calls use the initial entry exactly as the matrix states. Their whole old public constructor/read/namespace/error contract remains. An existing Source-aware option is not the discriminator.
- All old table/row/cell compatibility wrappers and checked-table reconstruction4552 remain Inactive. The explicit ordinary body Initial marker and real incoming Some are the only new active operands. This preserves current synthetic/legacy parser callers without classifying them by equal bytes.
- content_control append_modeled_content_child3313 and its table/row/cell branches forward the actual incoming context. Generic None stays Inactive, while the explicit ordinary initial control factory supplies Some. These are the same actual shared-parser methods, not a hypothetical model-table path.
- revision.rs accepted and physical paragraph readers forward only their actual supplied context. Immediate/deferred normalizer and refresh reads remain Completed/Incomplete. Legacy revision wrappers and semantic/drawing traversal which actually pass None stay None. No parsing of an ID creates a context.
- text parse_ordered_field_result's old compatibility entry remains inactive. Its two actual initial Field-result constructors receive Some from the actual ordinary construction, while the emitted normalization read takes its real frozen completed output. No wrapper allocates an arena from an absent observation.
- Every existing CT_P fragment wrapper stays inactive, including admitted/with-properties and checked consumers. In particular actual Field-cache validation8520, cached-comment check8596, comment projection20305 and annotation probe21157 remain no-origin. Upper fragment callers need no edits, because the shared wrapper is not promoted. Public standalone fragment input therefore retains its existing unbound comparison domain. This preserves that read API rather than silently treating every public parser call as a provenance admission.
- from_xml_with_word_input, from_xml_with_revision_facts and from_xml_with_prefixes_and_root remain inactive compatibility roles. No consumed-root assumption is strengthened. Public and internal synthetic users of these same wrappers therefore remain in the same no-origin domain.
- parse_simple_field, parse_simple_field_with_summary and observed-core None remain inactive in this routing. Remove the intermediate fresh-arena fallback and use only actual supplied contexts. Direct lower positive tests migrate to the real ordinary document/related factory, with the same literal payload and stronger receipt/alias assertions. No private hook is positive support. Authored Field::new and direct Field::parsed do not acquire an origin.
- Field/CT_P/CT_Sdt clone, equality and Debug retain the already adopted rules. No implicit model history or Source cache is consulted. Actual source-replacing/mutation and writer recipes remain the separately required full-chain work, not qualified by this census.

No complete Native caller implementation is claimed. The upper comparison fcc88369 stays frozen and its later adoption must use this actual construction geometry with the approved source-aware physical association. Missing association remains pending after the full old pipeline. A parser token, same slot, equal XML, story label or pointer alone does not satisfy it.

## Directed all-story and exclusion gate

Retain every rev2 table, alias, draft-bounds, error and omission control. Extend the real lower initial-source fixture to main body, table-cell, footnote, endnote, comment, header and footer, each with the SAME independently fixed eligible complex/SDT Field shape and existing namespace/opaque restrictions. Each must prove old constructor support before asserting actual source receipt, its literal physical control path/range and namespace/attribute/order custody. Separate same-bytes parts/kinds must have distinct real arenas, while actual construction aliases within each arena share the one holder. No author/date/PI values are printed.

Use actual main and related public ordinary constructors and the existing mandatory normalization2134 and27 Native controls. The initial related-factory positives cannot be replaced by private token manipulation or a broad public-fragment promotion. Genuine controls must preserve all original graph/destination/error expectations. A missing factory is not converted into final rider debt.

For F0, parse one Start/End empty paragraph through each ordinary factory and count the real A allocation/finalization even with zero Fields. Empty-element p stays the old A0 bypass. Count discarded candidate attempts and actual metadata capacities. Table Initial with two paragraph children has two local arenas. One initial block SDT containing those children has one shared arena. A Completed/Incomplete table descent adds zero initial arenas and keeps the parent's real bitmap. No Source-read absence is called zero total typed/metadata work.

Actual synthetic Field-cache, cached-comment, comment projection, annotation probe and drawing-body callers must retain no newly originating descendant tokens and the exact old results. Source/Root namespace and generic None controls stay. Add the field payload before each real call so a no-op source-policy branch cannot substitute for reaching the synthetic path.

Meaningful omissions separately drop one related factory's initial selection and one observed table handoff, then fail the actual supported child-origin assertion after constructor success. Exact restoration and affected GREEN are mandatory. Final all-story plus full27/2134, runtime and independent working proof remain unperformed. No compile/setup failure or generic Err is semantic RED or a kill.

END bounded revision3 proposal. Initial ingress source remains unapplied pending different complete pass3 and Root adoption. Independent approved recipes can continue.


## Root approved ordinary ingress revision3 implementation scope

Different full contract pass3 report764c7614904ff11a590056fb586c30d9add2980b3587b17de3eacd09b05c79e0 reaches zero defects, smells and nitpicks. Root adopts the complete proposal above for normal implementation in the nine named existing lower files. Existing caller matrix, inactive synthetic wrappers, observed table transport, exact ordinary related factories, old errors, actual arena work, all27, normalization2134 and all-story obligations remain binding. This approves the design and file scope only. It supplies no source, compilation, runtime, LOCAL or final acceptance. Carried upper comparison context remains frozen until its separate real-union reconciliation.


## Q-S961-INT-1446, directed route-vector assertion must not demand a product Debug derive

Actual checkpoint5 scoped all-target check exits101 with E0277 at text.rs35441 because the new assert_eq route-vector assertion requires Debug on private FieldProducerRoute. Root adopts the smallest test-only correction: compare the same complete literal route vector with assert and a fixed useful message. Preserve exact expected vector, actual route construction and all criterion sensitivity. No product derive, suppression, API or representation change. Failed compiler epoch850a46c5 and all7109 exact inputs remain immutable. Run the next applicable scoped check after the corrected coherent source freeze, without counting compiler failure as semantic RED.


## Q-S961-INT-1448, test work-counter size expression has an extra closing bracket

Actual checkpoint6 scoped all-target check exits101 because the cfg(test) counter expression at text.rs3583 to3586 has an extra closing bracket after FieldProducerPiece. Root adopts removing only that bracket so the existing size_of call and identical arithmetic operands typecheck. Preserve the fixed work-accounting expectation and complete failed epochd6e7f579/all7109 exact inputs. No product representation, Source allowance, derive, suppression or test expectation changes. Compiler failure supplies no semantic RED. Continue the approved lower implementation and run the next applicable scoped check after a coherent frozen checkpoint.


## Q-S961-INT-1449, inline constructor inventory name is shadowed by an old scalar

Actual checkpoint7 scoped all-target check exits101 with two E0608 errors at text.rs17782 and17783. A new inline component inventory array named before is shadowed by the existing comment-branch scalar. Root adopts renaming only the new inventory array and its new indexed references in inline_field_paragraph_from_facts to producer_before. Preserve the old scalar values, component ordering, actual operands and every fixed oracle. No algorithm, product representation, Source policy, allowance or error-priority change. The complete failed epochbc63fdc7/all7109 exact inputs remain immutable, and compiler failure earns no semantic RED. Continue approved lower work and check the next coherent frozen checkpoint.


## Q-S961-INT-1457, ordered owner roots need actual late-bound recipe operands

The actual ordered complex writer retains a normalized owner root without a slot describing that complete root recipe. Root selects bounded reconciliation through the existing private late-binding holder and recipe slots, as proposed in scratch Q1457-ROOT-RECIPE-PROPOSAL1 manifestc1136dbb and proposal83b27af8. Define O as actual ordered-owner roots, separate from A arenas, F Fields and C old clones. Each actual root registers one real immutable binding token on its existing arena, retaining only real direct-input/generated recipe operands and capacity. Initial aliases remain empty until complete old containing-read success. Normalized roots use actual completed output observation and fresh-holder completion after old normalization, identity and registry success. No builder, observation, early Arc, Source, new arena, lookup by XML or cyclic final descriptor may replace that operand. Preserve manual equality/Debug, old writes/errors and every27/2134/A1-A12 obligation.

The existing two-constructor control has two actual Field tokens and now two actual ordered-root tokens. Its source-derived proposed tuple is arenas2, registrations4, set_attempts2, sets2, with real token/recipe/layout/Arc/get work charged and all other literals unchanged. This is not runtime evidence or a budget allowance. Different affected material contract/source review must close the actual root representation, acyclic lifetime and this one counter operand before Root adopts the candidate or changes the fixed assertion. The uncompiled candidate remains preserved and root-specific continuation is paused. Unrelated approved caller work may continue.


## Q-S961-INT-1459, count actual ordered-root holder reads

Independent root-recipe pass1 ab8396e7 supports the bounded Q1457 representation, acyclic lifetime and exact source-derived registration tuple, but finds omitted get-attempt accounting at frozen ROOT-CANDIDATE6492 and9755. Root adopts instrumenting both actual holder reads, including empty attempts, through the existing real handoff counter without reordering them or changing old Results. Adopt the reviewed O-root binding representation and only the independently derived two-constructor registration operand2-to4, with real token/recipe/layout/Arc/read costs retained alongside A/F/C. No broader counter change, Source allowance or numerical budget is approved. Different affected successor must confirm both actual read sites and exact tuple before root-specific publication continuation or compilation of the retained candidate. All full caller,27/2134/A1-A12 and final gates remain.


## Q-S961-INT-1470, completed producer handbacks leave an unused private forwarding method

Actual checkpoint15 scoped all-target check passes but reports dead_code for FieldXmlRecord::replace_generated at text.rs9027. Root adopts removing this private method if the actual complete caller census confirms no remaining caller, while retaining its substantive frame-aware replacement path and every old byte write, Result and work measurement. Do not suppress the warning or add a dummy caller. Preserve the complete compiler epoch and all7109 exact input guards. Continue the approved lower implementation and qualify the next coherent checkpoint through the applicable scoped check. No semantic RED, runtime or final acceptance follows from this compiler result.


## Q-S961-INT-1472, frame-aware consumers leave an unused private result adapter

Actual checkpoint16 scoped all-target check passes but reports dead_code for FieldXmlRecord::into_word_mapped_parts at text.rs9252. Root adopts removing this private forwarding adapter if the complete actual caller census confirms no remaining caller, while retaining substantive frame-aware result construction, old byte writes, errors and work accounting. Do not suppress the warning or create a dummy caller. Preserve the compiler epoch and all7109 exact source guards. Focused tests may first run against this unchanged frozen source, then continuation removes the unused adapter and requalifies affected checks. No semantic RED or final acceptance follows from a compiler warning.


## Q-S961-INT-1473, focused revision-constructor source receipt is absent

Actual checkpoint16 focused BODY5 fails at text.rs39052 because constructor.revision_sources lacks the literal Revision0 route expected by the new genuine hyperlink/revision control. The exact catalogue and constructor succeed before this assertion. Root adopts primary-source reconciliation of the real containing constructor, event route and receipt producer before remediation. Preserve the actual first frontier, fixed control and all older behavior. Repair the implementation if a required supported receipt is missing. Change an oracle only if unchanged real constructor policy independently proves a mistaken premise, with affected independent assessment before adoption. Do not call this an intentional OLD mutation kill or invent receipt origin.

## Q-S961-INT-1474, simple Field output controls disagree on instruction padding

Actual checkpoint16 focused BODY6 and BODY9 fail exact output assertions at text.rs39802 and39505. Actual instruction is PAGE while new expected output retains surrounding spaces. Root adopts primary-source reconciliation of the unchanged simple Field parser and actual writer path, preserving all old bytes, errors and actual source-fragment predicates. Establish whether the approved observer changed behavior or the new literal assumes padding that the old writer already normalizes. Do not infer a replacement literal solely from failed output. Fix the owning implementation or independently justified test premise, retain the complete failed receipts, then rerun affected focused controls.


### Q1473 and Q1474 primary-source disposition

Root adopts the independently source-derived recommendation for affected preflight. The ordinary initial paragraph producer sets the Paragraph route, hyperlink context retains it and the actual revision appends Revision0. Correct only the new test contains-key and manual recorder route operands to Paragraph plus Revision0. The separately wrapped refreshed revision root uses its actual empty parent route and remains unchanged. No product receipt or new token is required by this correction.

The unchanged classifier trims instruction raw before simple materialization, and the old writers emit that modeled raw. Correct only the two new output-header literals to PAGE, retaining the original padded wire inputs, source offsets, opaque/attribute predicates and every later assertion. Frozen Base/current parser and instruction-writer sections are byte-identical. Failed output is corroboration, not the source of a new expected value. Different affected candidate assessment and fresh focused execution remain required before these changes qualify.


## Q-S961-INT-1476, sparse simple Field publication lacks a complete retained recipe

Actual reviewed-correction focused epoch has LIB0 and three exact positive catalogues. The revision and ordered-simple controls pass. The sparse-simple body reaches its correct old emitted-byte assertion, then fails at text.rs39509 because completed_observation yields no complete retained source recipe. Root adopts restoring the actual supported producer handback at the executing sparse writer boundary, using real emitted segments and source frames with all metadata work counted. Preserve old bytes, Results, padded input geometry, inactive controls and every fixed opening/control assertion. Do not fabricate origin from bytes or length, promote an unrelated None, or weaken the required receipt. First identify the actual invalidation frontier and implement the smallest approved-path correction, then qualify the affected body and review the changed source. The earlier wrong output-header premise remains separately resolved, with its old failure preserved.


## Q-S961-INT-1477, ordinary nested simple Field construction loses its actual Initial context

The frozen checkpoint18 text.rs16199 possible_nested branch calls the inactive ordered-result reader, then returns its populated Field after16235 without binding its actual root slot. Root adopts forwarding the existing selected result context to the substantive observed reader in the genuine Initial case, reserving the enclosing Field slot before actual nested construction and installing its binding only after the old successful construction. Preserve actual containing arena, physical route and old Results. Caller None stays inactive, with no new local arena, parse or Source. Retain the exact beforeimage and directed ordinary constructor controls, then qualify actual affected execution. This is a source-located implementation omission, not an already executed semantic RED.

## Q-S961-INT-1478, ordinary populated simple Field return omits its enclosing binding

The frozen checkpoint18 text.rs16323 plain populated simple branch assigns the old successful Field and returns without installing the actual containing producer slot. Root adopts reserving and binding that real root through the same approved Initial context and only at old successful return. Preserve original input, output, errors, real arena sharing and all metadata work. Keep caller None inactive and do not infer origin from later serialization. Retain the exact old branch and independent fixed ordinary-constructor controls before actual qualification. No new Source, arena, public API or parser is approved.


## Q-S961-INT-1480, attribute handbacks must use actual event ranges without pointer-derived origin

Automatic approval review rejected a proposed attribute-handback shell edit before execution because it derived provenance through raw pointer arithmetic, contrary to the standing no-pointer-origin rule. No command in that rejected call ran, and checkpoint19 source remains the latest frozen implementation. Root adopts a direct executing-event lexical-range alternative using actual writer operands and already proved source frames. Do not retry the rejected script, execute it indirectly, infer origin from addresses or equality, or relax generic partial-cut refusal. Freeze the safer candidate with actual caller/range correspondence before qualifying it. Preserve the rejection as an authorization frontier, not a product failure or semantic RED.


### Q1480 explicit executing-event ranges adopted

Different affected alternative contract review reports zero defects, smells and nitpicks for proposal611142dc and manifestb91363e6. Root adopts its explicit actual-event lexical key/value ranges, existing iterator ordinal correspondence and real piece-push operands for both simple/complex piece consumers and both instruction calls. The existing legacy selected-range producer may return that same successful range to its two actual consumers and existing unit control. Preserve actual old writer/error/resource order, Generated material and inactive None behavior, with all metadata work charged. No pointer-derived origin, rejected-script retry, new public API or Source allowance is approved. Actual changed-source assessment and affected execution remain required after implementation.


## Q-S961-INT-1482, actual nested-owner edit still lacks its complete writer receipt

Actual checkpoint20 focused BODY12 fails at text.rs40027 after the genuine public nested-owner edit because its complete observed owner receipt is absent. Root adopts locating and completing the actual typed-owner writer handback, with real opening/body/closing operands and existing current frames. Preserve old output, held/source state, all independent qualified output assertions and strict generic-cut refusal. No fabricated endpoint, equality, QName, pointer-derived origin, added Source credit or weakened receipt predicate is approved. The thirteen healthy bodies and this actual first frontier remain preserved. Qualify the repaired supported caller and independently assess any materially new boundary proof.

## Q-S961-INT-1483, legacy-form control reaches an old malformed-owner refusal

Actual checkpoint20 focused BODY15 reaches text.rs40291 and receives InvalidValue malformed legacy form owner before its planned selected-range assertions. Root adopts primary-source reconciliation of the exact constructed form, ordinary reader support, existing successful mutator requirements and unchanged predecessor path before changing code or an oracle. Determine whether this is an unsupported fixture premise or a regression in the actual producer. Use a genuinely supported old owner to exercise the intended actual caller, preserving selected/missing branch coverage, encoded bytes, old errors and all later fixed predicates. Do not classify the early refusal as semantic RED or extend old legacy support silently. Preserve the original receipt and independently assess any corrected test material before execution.


### Q1482 and Q1483 affected candidate adopted

Different affected source pass0f47a61c closes candidate7fc758e7 at zero defects, smells and nitpicks. Root adopts deriving the paragraph parent route from the actual owner field_slot route, stripping exactly its terminal Paragraph because the substantive paragraph emitter supplies that step. The refreshed result root with route Paragraph still yields an empty parent. Missing or incompatible slots invalidate metadata only. Keep the existing typed SDT complete opening/content/closing emitter and strict generic-cut rejection unchanged. No new boundary token, input inference, Source, allowance or old Result change is selected.

The complete legacy parser is byte-identical to the claim Base and requires sizeAuto or size before checked. Root adopts only adding sizeAuto to the shared checkbox test beforeimage, retaining both selected/missing-value branches and all later fixed predicates. The malformed original fixture and its actual early refusal remain preserved, with no semantic RED or support expansion. Actual restored execution remains required after the separate application phase.


### Actual checkpoint21 affected lower qualification

Fresh lib build and fifteen exact positive catalogues precede fifteen actual passing bodies at checkpoint21. All7109 source guards remain exact and no compiler warning occurs. The source-derived result-slot parent correction reaches the actual complete nested-owner receipt, and the admitted checkbox fixture reaches both selected/missing legacy range branches with all old predicates unchanged. The old missing-receipt failure and malformed-fixture refusal retain their distinct meanings. This closes those affected observations only. Complete caller/work closure, real upper/revision union, full27/all2134/A1-A12, LOCAL, installed and all original final riders remain pending.


## Q-S961-INT-1484, final constructor route and input indexes need complete real-work observation

The actual lower census at text.rs3950 to3980 identifies final route/input index construction not fully represented by current capacity and visit counters. Root adopts observing its actual traversals, entries, lookup attempts and retained capacity at the executing sites under the existing A/F/C/O and real-work contract. Preserve old bytes, Results, source authority and every existing numerical allowance. Do not substitute fixed markers, hide inactive storage, or adjust old literals from a measured output. Any genuinely changed source-derived counter expectation needs separate explicit material review before adoption.

## Q-S961-INT-1485, completed bitmap construction needs complete real-work observation

The actual lower census at text.rs4030 identifies completed bitmap work not fully represented by current observation. Root adopts recording actual construction visits and allocated/retained capacity, including reached early paths, through the existing counters. Preserve actual parent bitmap transport, completed/incomplete modes, synthetic None behavior and all old numerical limits. This is closure of the approved measurement obligation, not a new Source allowance, constant zero claim or permission to weaken an acceptance predicate.


## Q-S961-INT-1486, unrun related-factory slot literal omits its ordered-result root

Independent INT material pass1 records the immutable checkpoint21 text.rs39200 expectation1 against two actual field_binding calls at16406 and16415. Root adopts only changing that unrun field-case expectation to2, one actual Field token plus one actual ordered-result O-root token. This agrees with the already approved two-constructor tuple2,4,2,2. Preserve all five related factories, actual control origin, arena/set/empty partners, inputs and every other literal. No runtime failure or measured output supplied the corrected operand. The new nested-fixture expectation3 remains prospective until its exact material and actual execution qualify. Different checkpoint22 affected assessment must confirm this precise correction and all retained predicates.


### Actual checkpoint22 nineteen-control lower qualification

Different affected source and actual runtime assessments both reach zero defects, smells and nitpicks. Root adopts checkpoint22 finite nineteen GREEN under manifest37b2a3d442bc92a0ba987f8982b72826f413514a1000e05e8bd190f82b4d8405. Scoped check0 and fresh lib build0 have no compiler warnings. Nineteen exact positive catalogues precede nineteen actual passing bodies, with all7109 guards exact around every child.

The previously unrun related-factory and block/table controls now pass. Actual all-story lower refresh preserves original control custody and held aliases across main, footnote, endnote, comment, header and footer, with two genuine nested changes and independently fixed reopened semantics. The reached index/bitmap work control also passes its Empty, F0, allocation, repeated-begin and short-circuit predicates. These actual finite outcomes do not establish complete resource bounds.

Prepared omission operators remain unexecuted and need a separate grant, meaningful first-frontier classification, exact restoration and healthy requalification. Full27/all2134/A1-A12, complete lower caller/work closure, current Root upper comparison/revision union, full working microscope, installed and every original final rider remain pending. Earlier failed epochs and their unvisited tails remain unchanged. No LOCAL/provider or status transition follows.


## Q-S961-INT-1487, omission runner must restore a known mutation through guard failures

Different source-only controller review finds that post-application authentication runs outside the restoration boundary, and that full-roster authentication inside finally can itself prevent the selected exact inverse. Root adopts putting the first mutation write inside the boundary and separating selected-source restoration from unrelated guard success. Restore only the exact known mutant, preserve unknown selected-source bytes, retain original acquisition or guard errors, and require full-good authentication before any restored compilation. Add finite scratch fault controls for unrelated drift, failed guard persistence and unknown selected bytes. The first unexecuted runner remains immutable. No mutant, compiler or product failure occurred, and no execution or semantic kill is granted. The existing S96.1 F-X387 story owns this controller finding.


### Q1487 source closure and actual ordinary factory sensitivities

Root accepts different controller successor pass2 at zero defects, smells and nitpicks. The mutation boundary now precedes the first write, independently restores only a known selected image through unrelated guard failures, preserves original and restoration errors, leaves unknown bytes untouched and requires complete-good guards before healthy compilation. Six bounded synthetic restoration controls pass without product mutation. The original unrun defective runner remains immutable.

Two separately granted actual omission epochs then compile successfully and fail only their intended substantive assertions. The notes ordinary Initial omission reaches text.rs39429 after real note admission and the earlier main case. The Observed table-cell paragraph omission reaches text.rs39670 after typed control/table/cell/Field admission. Each exact known inverse restores all7109 good inputs, and a fresh library build, positive exact catalogue and affected body return0. Different actual runtime assessment2ccc43b9 independently authenticates both bounded meaningful omissions and restored GREEN at zero defects, smells and nitpicks.

Later mutant predicates remain unvisited. These facts qualify only the two reached factory/handoff sensitivities, not blanket101 credit, complete lower resource bounds, the upper bridge,27/all2134/A1-A12, working microscope, installed or any original final rider. No feature status changes.


## Q-S961-INT-1495, the27 literal obligations need real lower and Native consumers

Different upper bridge contract pass1 identifies that several frozen LITERALS rows require Native correlation, conversion/error priority, captured-object sensitivity or modeled coverage unavailable to the lower properties API. Root adopts an explicit complete lower/Native crosswalk retaining every literal and obligation. The lower properties selector must prove actual legacy parity and source observations through existing callable OXML APIs. Native-only typed joins, owning Error::Other, coverage mutations, source-budget competitors and lifecycle assertions remain actual Native controls. Do not add a reverse crate dependency, fake lower API, ignored case or documentary pass to claim all27 as lower execution. Different affected contract closure precedes bridge implementation, with exact row-to-selector/operand/assertion ownership and unchanged original gates.


## Approved current-source upper bridge reconciliation

Root adopts this complete current-source bridge after different full contract pass1 establishes its actual creator/parser/consumer mechanism and different literal distribution pass1 closes its sole Q1495 defect at zero defects, smells and nitpicks. The source union remains an implementation START image with inherited fcc behavior, not a completed bridge or runtime result. The actual approved Q1350/Q1357/Q1361/Q1366/Q1373, ingress and accounting semantics remain binding. All prior actual epochs and every original gate remain separate.

## Exact current source ownership

Current Root comparison is af4e8e3f465067023d59a8b39204edef8c8699b0ff4ad529098cd7aba1f23320. Worker comparisonfcc88369 is dirty owned F387 source against Base31c31b74. The actual three-way production merge is marker-free. Its only two conflicts are overlapping test insertions with Root F391 tests. Keep its marker-free production prefix. Preserve Root's entire existing test region, inserting the two complete, unique F387 additions in the existing module at its beginning and before its existing close. Removing just those two additions restores Root's complete test region byte-for-byte. Do not choose either interleaved raw conflict side as a complete source block.

The two inherited additions are55076 and98973 bytes. Their exact assertions, fixtures, source-shaped domains,44 cells, Q195 lifecycle and original seven support selectors remain unchanged. The reconciled comparison START image is6b892be100c71fe6e3d3617989fac8bce1a2596f28bad2d05f749f387a727d5a. It parses with pinned standalone rustfmt, but has no actual typecheck or runtime qualification. Existing fcc raw-fixture trailing whitespace is preserved, not silently reformatted into different input text.

Worker upper revision4acc8bac equals its claim Base exactly. It contributes NO owned revision hunk. Proposed revision remains current Root590b5635, including F406 extraction, paired whole-paragraph moves, original qualifying constructors, count, scope and RenderState behavior. Both revision diffs are intentionally empty. No stale upper revision transplant or duplicate lower revision-root capture is selected. Current lower observations come from frozen checkpoint22, never a transient sensitivity image. F380's other Root files remain outside this patch.

## Actual two metadata creators

The reconciled SourceSnapshots::paragraph source choice is at13379. It follows capture_field_occurrence at13365, which already binds the real input_role, story, current owner path, Field slot, local physical window, original result ancestry, root/parent scope, part span/hash and display association. Replace ONLY its old detached/source_replacement/fallback choice with one call to the actual lower Field::comparison_source_observed. That method exists in frozen22 text.rs12826. Detached and ParsedRaw move their actual returned Vec. PhysicalFallback uses the same captured physical bytes as before and supplies no lower input frame. Do not call an additional Field source getter or replay the discarded old writer.

Construct the already approved owned FieldMetadataOrigin from bounded copies of this exact successful occurrence and display association. Do not clone FieldSourceOccurrence wholesale because its source String is an entire XML copy. The local source and returned XML remain local borrowers, not projection-owned XML. Move receipt into origin.producer exactly once. End the snapshots borrow before running mutable projection operations. Existing UTF8 conversion, actual_root_bindings, field_scopes insertion, paragraph framing and preprocessing preserve their old Result order.

The second creator at13930 is the actual direct Field child of SourceSnapshots::control. It retains its existing physical source selection and producer=None. It does NOT acquire another lower getter or execute a Field writer. Hoist its existing field_result_source_paragraph and source_without_text_properties calls in the same order, construct the owned projection from the just-captured real content window/scope, and move it into field_source_metadata only after the same old Results succeed. Do not give this creator a made-up Detached frame.

Both creators install Arc<FieldSourceMetadata> only after successful old residual construction and pending proof closure. Prepared descendant binding, FieldCloneBinding save/replace/reverse restoration and field_source_facts carry that complete Arc. field_source_facts still returns only &record.legacy to the existing compare_field_xml same-source shortcut. Actual Field equality plus exact old legacy facts remain that shortcut's predicates. Qualified metadata equality is not an early-return substitute.

## Required private parser-coordinate handoff

This is a concrete caller reconciliation, not a new Source API. Root story_document3338 calls story_wrapper but discards its actual body offset. Frozen22 paragraph Initial descriptors store executing-reader ranges at text3810. Body block-control Initial descriptors store the actual selected body event range at lower document15049. A paragraph inside such a control/table shares that enclosing root arena. Therefore immediate-paragraph length, a root name or an equal source buffer cannot identify every input root.

Retain the existing successful story-wrapper body's exact parser range at the SAME actual read. A substantive private story_document_with_input shares the current wrapper/read body and returns `(CT_Document, Option<Range<usize>>)`. The range uses the actual returned wrapper offset and existing inner.len after the old successful CT_Document read, checked inside that actual Vec length. A metadata inconsistency yields None/pending, never a new earlier Oxml error. Existing story_document keeps its signature by moving out the same model for old standalone consumers. The new helper has real G and P callers, not a forwarding-only new facade. No second wrapper write, reader, model clone or public signature is added.

The producing callers are the two actual main P reads in compare_with_options, the two ordinary related-story P reads in compare_story_inner_impl, main G normalization, related-story/note G normalization and the actual textbox G/P builders. Preserve each caller's existing story label, part/source coordinates and paired textbox host domain. Held-only reply checks and the converted-source structural witness keep their old legacy model-only result. Alignment-only reads retain their actual context when their snapshots can supply P metadata, without acquiring a G coverage decision. CURRENT-CALLERS lists every current production story_document reference. No remaining call may silently assume its model came from the whole raw part instead of the private wrapper.

Carry this private parser range alongside the actual CT_Document read into its SourceSnapshots capture, separate from SourceCoordinates. Parser coordinates refer to the exact wrapped model input. SourceCoordinates and part_projection refer to the actual package part and existing masked/physical mapping. They are different units and must not be substituted for each other. Use the same existing selected body/child spans and owner ancestry to retain the actual parser-owner range. Preserve the active ancestor arena below an observed block control. A pure ordinary table starts no arena itself, while its actual Initial paragraph/control reader supplies that root. None and synthetic Field-cache/projection readers acquire no fabricated ordinary parser context.

At an existing selected child extraction, source_child's old reader already reaches the exact selected Start/Empty event. It can retain that event's actual parent/child element ordinal path, input opening end and span before the same source_fragment call. The old namespace-closure producer is insertion-only: frozen22 lower document5479 writes the original prefix, actual declarations, then original suffix. It leaves every other byte untouched. Thus after the same successful call, its actual output-length increment measures ONLY the generated insertion length. This is a coordinate transform after actual event/parent selection, not origin inferred from length. Together with the same executing opening event, it transports the exact selected owner/path and namespace insertion without another XML read or new public helper. Existing namespace/error order remains first. None compatibility consumers retain no path/range rosters.

Extend the ALREADY approved source_child_observed concrete core so its two real usages, FieldMetadataProjection and SourceSnapshots owner-coordinate capture, consume that same selected event and successful namespace-only transport. Record only sparse spans, opening edits and element ordinal paths. Do not create a byte map, duplicate scope strings per descendant, clone a model/root XML, or infer an ancestor by choosing a same-length root. The old source_child facade and all legacy callers keep their signature and semantics. Additional private return operands and their actual callers must be source-frozen before a compiler grant.

Resolve every receipt Input only against the same actual read context and a uniquely corresponding captured source-owner range, then verify it contains the actual captured Field and control paths. Every Frame reference must be older, complete and in bounds. Piece lengths, final length, control/opening ranges and original source fragments must be checked. Generated pieces and openings never receive original payload ownership. Repeated input segments remain repeated occurrences. A mismatched role, story, parser range, selected current Field association, part/host context, path, order or multiplicity is pending correlation, never success by equal XML or a global pointer. Context from a different live SourceSnapshots frame cannot repair it.

The current generic clipped-control and legacy unproved fallback remain strict. Missing required association for a promised positive is an implementation failure to close, not a new supported refusal or conversion to final-only debt.

## Actual lower residual and display consumers

The current frozen lower properties.rs892 function protected_source_residual_with_field_controls exists with the exact owned observation types at792-858. In field_source_metadata9133 replace each reached old residual call with this observed facade, rather than call both. Simple input still reads direct Run residuals before shell residuals, then emits shell-first legacy facts. Complex input retains its one whole-view read. Preserve complete opaque/QName/effective namespace context. Never parse a fact string or call a new XML interpreter to discover source controls.

The approved projection owns one sparse arena and actual view/edit transforms. source_without_text_properties and source_without_run_root_attributes reborrow it at their existing event/removal sites. source_child_observed reborrows it at the two existing field metadata extractions. Attribute/property/removal/namespace transforms use those exact executing operands. A local XML String remains the sole XML owner and is dropped after final record construction. No projection or final record borrows it or a frame.

The G-only typed coverage comes from the existing graph_owner actual Some(owner) arm and graph_paragraph/graph_links/graph_control_links traversals. Their final optional coverage borrow records the actual accepted run/control paths and normalized scalar/presence values during those SAME visits. Other graph callers pass None. Physical-run-only graph_owner has no invented CT_Sdt coverage. Current CT_Sdt.properties and CT_Sdt.content are public concrete fields, with CT_SdtPr alias/tag/id/type/data_binding and CT_DataBinding prefix_mappings/xpath/store_item_id at frozen control94/178/1305. No new model getter or full CT_P clone is necessary.

GuardField::qualify_display keeps its existing source-aware NsReader, strict rPr residual and owner/fragment checks. It records the actual physical-node path concordance during that SAME successful walk, joining source observations and G typed coverage once. It cannot treat modeled_nodes as authority without that join. Store only immutable successful qualified decisions and guard-site facts, not a borrowed CT_Sdt/model/frame. Expose those decisions to SourceMetadata::body and its run/paragraph/table/row/cell/control recursion through the approved final optional borrow. The three current body consumers and standalone paragraph_contains_fields are explicitly inventoried. Standalone calls pass None and preserve legacy behavior.

P snapshots carry observations without G coverage. Their original-biased policy can be bound only at the actual common/pair publisher with its retained original CT_Sdt and already checked occurrence/role/owner/slot/root proof. No extra graph_owner or checked Field getter is called in P to fabricate coverage. Both GuardItem.content_metadata field records and the independent GuardField/display channel must reconcile their four actual selected payload pieces, strict remainder and modeled coverage. A direct guard with no publisher receipt compares all four pieces and the strict core. Unknown attributes/children, unselected duplicate metadata, opaque sdtEndPr, nontext events, cross-owner structure and Field graphs remain protected. Exact old no-op/legacy shortcuts and ignore_fields left bias remain unchanged. Top-level ignore_formatting does not silently change cached-result inner policy.

## Work, error and custody closure

Actual source reads, two input captures, all old Field/Source numerical guards, parser admission, held and first-error ordering remain. New observation contradiction is retained pending until the complete creator's old source/UTF8/preprocessing/residual Result succeeds. No added check may preempt an old namespace, attribute, shape, graph or resource error. Candidate publication stays atomic, with actual held handles and input package bytes unchanged on Err.

Count real parser-context scalar/path storage, sparse ancestor/path transforms, receipt DAG/frame/piece/control/opening visits, actual vector capacities, lower residual work fields, actual decoded/copy bytes and immutable Arc copies at their executing sites. Neither observations nor cached results grant Source or output credit. SourceCoordinates/part maps are not normalized-output budget maps. No limit, reset, extra allowance or test tuning is added. Shared Arc<FieldSourceMetadata> prevents full receipt/fact/projection cloning through the existing clone/restore path. Operation-only mutable holders and read contexts must not survive inside final records.

Source-free and ignored/no-op cases keep their old selection and old Source read counts. New metadata work must be reported honestly where reached, including incomplete/early paths. No fictitious zero work follows merely from unchanged XML. Empty/new PhysicalFallback has no invented original input. Plain legacy getters and synthetic inactive routes stay inactive.

## Concrete remaining execution and review gates

The exact lower selector properties::tests::f387_field_control_sites_keep_legacy_and_opaque_facts is specified by the approved COMMANDS but is not yet applied in frozen22. Its reviewed prospective candidate covers the actual25 XML-bearing rows and53 frozen inputs with legacy Result/facts parity and independent source paths/ranges/order/opaque/namespace assertions. All27 complete obligations remain the conjunction of those actual lower projections and every remaining Native assertion in the adopted crosswalk below. Two rows are Native-only, and other rows require both layers. Do not claim a catalogue, lower execution, typed equality or complete-row support from documentary names or unvisited Native conjuncts. Preserve all existing lower tests and original2134 inventory, adding the focused controls without renaming away a gate.

The fourteen unique existing upper F387 tests from the two complete insertions provide a single-binary batch. Retain original seven exact selectors,44 cells and Q195 lifecycle. Add directed actual-context subcases within their existing work/guard carriers: distinct wrapper prefix sizes, leading sibling/opaque elements, ordinary table versus observed block-control/table input roots, equal-text wrong role/story/owner/part, repeated detached source pieces, failed prior source Result and pending observation, generated openings, clone/restore and both metadata channels. Prove namespace-only coordinate changes after actual producer selection, not a second read or normalized expected output. Retain every original fixed input, direct negative and independent A/R baseline.

A source freeze precedes any compiler. Root assigns one exclusive target/lane and actual build JSON artifact, exact manifest/lib/test/features and copied executable hash. Catalogue must be sole-positive before each actual body. Build/setup failure is not semantic RED. Finish scoped lower+upper typechecks and applicable all-features artifacts before accepting genuine27, original2134 and all fourteen upper outcomes. Required meaningful omissions and restored GREEN retain their actual source identity. Then independent full working microscope over current union, current owned HLD and actual tests, plus changed-crate strict/static. Installed Python/CLI, full union, Word/schema/hash49/resource/RSS/SemVer and all final riders remain pending as required. This proposal supplies none of those runtime gates.

## Selected private coordinate interfaces for authoring

The following Native types/methods are NOT current callable APIs. They are the finite private reconciliation selected for the next implementation phase. They add no public surface or numerical Source work contract. Original lower observation APIs remain exactly their existing adopted forms.

```rust
struct NativeParserCoordinates {
    owner: Range<usize>,
    arena: Option<Range<usize>>,
    path: Vec<usize>,
    opening_added: usize,
}
struct FieldOccurrenceSource<'a> {
    owner: usize,
    source: &'a str,
    bounds: Range<usize>,
    scopes: (NamespaceBindings, NamespaceBindings),
    parser: Option<&'a NativeParserCoordinates>,
}
enum SourceChildObservationRequest<'a> {
    FieldView(&'a mut FieldMetadataProjection, usize),
    OwnerCoordinates(&'a NativeParserCoordinates),
}
fn story_document_with_input(
    inner: &str, bindings: &[(String, String)],
) -> Result<(CT_Document, Option<Range<usize>>)>;
fn source_child_observed(
    parent: &str, span: Range<usize>,
    observation: Option<SourceChildObservationRequest<'_>>,
) -> Result<(String, Option<usize>, Option<NativeParserCoordinates>)>;
impl SourceSnapshots {
    fn capture_field_occurrence(
        &mut self, field: &rdocx_oxml::text::Field, slot: usize,
        input: FieldOccurrenceSource<'_>,
    ) -> Result<()>;
}
```

The occurrence record has two actual consumers, the existing paragraph and direct-control Field creator. It groups their existing source/window/scope operands plus actual parser context rather than adding another ungrouped eighth operand or a lint suppression. It is borrowed only during capture. NativeParserCoordinates.owner is the original executing-reader owner range, arena is the actual containing Initial root range, path is physical element ancestry relative to that arena, and opening_added describes only the current view's root namespace insertion. It has no part name, Source object, model/XML storage, generation state or Source authority. Its actual path copies and capacities are charged, including zero-Field work if the actual capture reaches them.

The optional concrete child request has two actual consumers, the sparse Field view projection and the existing SourceSnapshots typed-owner traversal. They share one substantive old child namespace read and one old namespace producer, not two readers or a generic observer callback. The old source_child compatibility facade passes None and returns only the first tuple member. Field view consumers receive the view handle. Owner-coordinate consumers receive the real child coordinates. No String is duplicated into either observation. Borrowing ends at the actual successful source_child call before recursive model dispatch or final record moves.

SourceSnapshots::body, content, paragraph, table, row, cell and control gain a final optional parser-coordinate borrow, except body takes the actual optional parser-body range from the story read. Existing source_child calls in these methods request child coordinates only when their current actual read context exists. The body seeds coordinates from its actual selected original body span and parser body offset. Paragraph and block-control Initial roots establish the actual arena only where no incoming observed arena exists. Table/row/cell do not independently renew it. Inline/nested control and observed table descendants keep the same parent arena, exactly matching the adopted nine-file factory census. This is the known actual input construction path, not an arbitrary model passed to a standalone wrapper.

The existing namespace scan records each reached element ordinal, including unknown/foreign siblings, while retained text/comments/PI do not consume an element index. No later QName search repairs a missing path. Correct the child parser range with the actual parent's namespace-only opening addition and preserve the actual old source window. For selected child namespace closure, generated insertion bytes alter geometry only after the actual same-call producer, never input identity. Track original and emitted paths separately where a view deletes/replaces nodes. Noncontiguous detached frames use their actual repeated lower pieces, not a single affine assumption across the whole Field.

capture_result_descendants forwards the actual parent parser context with the existing result-origin transform. It does not pretend its synthetic prepared paragraph is a fresh Initial input. revision_result groups its existing parent/ordinal operands with this optional borrow in one tuple, avoiding argument-count inflation, and preserves both real paragraph/control callers. Clone binding saves/restores this bounded owned metadata through the same record Arc, not a new read context tied to another frame.

compare_body replaces its existing document operand with `[(&CT_Document, Option<Range<usize>>); 2]`, without increasing its argument count. It installs the corresponding actual parser range for each existing original/edited source capture. guard_source_body_at and its old private facade similarly pair the model with that read's optional range. project_source_body adds the same explicit optional range as its final seventh operand for its original, source-faithful model. The normalized analysis clone cannot supply it. All production story_document consumers in CURRENT-CALLERS must either retain the actual returned range for these captures or explicitly discard it for their old held/conversion-only structural use. Existing test callers must obtain a range from their actual same model read when they assert a qualified source origin, not pass an invented zero offset.

Existing SourceMetadata::body and its six recursive methods receive the already approved final `Option<&FieldQualifiedControls>` borrow. graph_paragraph, graph_links and graph_control_links receive the approved final mutable coverage borrow. qualify_display consumes coverage from its actual source snapshot and emits owned qualified decisions during its existing reader walk. field_source_metadata owns `Option<FieldMetadataProjection>` and returns the approved FieldSourceMetadata. The two preprocessing helpers temporarily reborrow that projection. Its two child extractions use SourceChildObservationRequest::FieldView, then move the one final projection into the immutable result. These are substantive actual capture/consumer operations, not forwarding-only new wrappers.

This private handoff is the selected minimum for independent contract assessment. It does not claim these methods have been written, that the reconciliation START image implements them, or that a future call missing its actual operand may be accepted as positive. Freeze every actual changed signature/initializer and complete finite caller migration before compilation. No public Field getter, Source enrollment, original-input credit, arbitrary parser promotion, new quota, trait, file or module is selected.

### Adopted complete literal layer crosswalk

The exact original frozen LITERALS and every Native_remaining obligation in its identically named row remain unchanged above. This crosswalk adds actual layer and carrier ownership, never a substituted expected result. It is derived without alteration from independently reviewed crosswalkdbc46c9c and material manifest69b2ce5b. All53 XML operand hashes retain their original strings. The lower25/53 candidate is prospective until applied and run. Every Native typed, correlation, conversion, coverage, error, work and lifecycle assertion below is mandatory and unvisited until actual qualification. Seven named Native carrier families already exist in the reconciled source. Missing coverage row26 still requires its exact private error and atomic strict legacy state, never successful fallback credit.

```json
[
  {
    "row": "sdt_entry",
    "lower_operands": [
      {
        "side": "original",
        "sha256": "efa3c7b9dd40a5be005c6227b426d898cf4d0d10e8103c0491490cea01cb59f6"
      },
      {
        "side": "edited",
        "sha256": "6a1a07a8439279fdcf35240803d63a8694ea08e9b1777de5cadf241575ce017c"
      },
      {
        "side": "accept_baseline",
        "sha256": "efa3c7b9dd40a5be005c6227b426d898cf4d0d10e8103c0491490cea01cb59f6"
      },
      {
        "side": "reject_baseline",
        "sha256": "efa3c7b9dd40a5be005c6227b426d898cf4d0d10e8103c0491490cea01cb59f6"
      }
    ],
    "source_count": 4,
    "lower_selector": "properties::tests::f387_field_control_sites_keep_legacy_and_opaque_facts",
    "lower_assertion_ownership": "Actual old/new OXML Result and residual facts parity. Fixed literal geometry, path, event order, raw declaration values and complete effective namespace maps where namespace-valid. No Native typed or display equality assertion.",
    "Native_selectors": [
      "comparison::tests::protected_formatting_mixed_field_keeps_cached_control",
      "comparison::tests::protected_formatting_field_and_outer_control_keep_separate_ignore_policies"
    ],
    "Native_operands_assertions": "Exact frozen original/edited and A/R baseline literals, real independently captured Field/control consumers, Run/Word/Character modes and original ignore-policy combinations. Both destinations retain actual original openings under original-biased policy. Preserve Q195 held/save/reopen/no-op lifecycle and source-budget gates."
  },
  {
    "row": "content_entry",
    "lower_operands": [
      {
        "side": "original",
        "sha256": "5c43b536f041ee243ea1ec24649e5992cdf6e71aee4916872272c85976ab285d"
      },
      {
        "side": "edited",
        "sha256": "20aa2ac47b0c1291912c3a883ead692d24cd04afab53d57bea8a3e2d3bba7e3c"
      },
      {
        "side": "accept_baseline",
        "sha256": "5c43b536f041ee243ea1ec24649e5992cdf6e71aee4916872272c85976ab285d"
      },
      {
        "side": "reject_baseline",
        "sha256": "5c43b536f041ee243ea1ec24649e5992cdf6e71aee4916872272c85976ab285d"
      }
    ],
    "source_count": 4,
    "lower_selector": "properties::tests::f387_field_control_sites_keep_legacy_and_opaque_facts",
    "lower_assertion_ownership": "Actual old/new OXML Result and residual facts parity. Fixed literal geometry, path, event order, raw declaration values and complete effective namespace maps where namespace-valid. No Native typed or display equality assertion.",
    "Native_selectors": [
      "comparison::tests::protected_formatting_mixed_field_keeps_cached_control",
      "comparison::tests::protected_formatting_field_and_outer_control_keep_separate_ignore_policies"
    ],
    "Native_operands_assertions": "Exact frozen original/edited and A/R baseline literals, real independently captured Field/control consumers, Run/Word/Character modes and original ignore-policy combinations. Both destinations retain actual original openings under original-biased policy. Preserve Q195 held/save/reopen/no-op lifecycle and source-budget gates."
  },
  {
    "row": "nonempty_alias_control",
    "lower_operands": [
      {
        "side": "original",
        "sha256": "1a8fd382193bb8d54cce63fa2686cfa0a7cdd4c794875e791530d4d8f878f26d"
      },
      {
        "side": "edited",
        "sha256": "8f40048737431f3d18d6d7da150a814fafefb2809b190d895a7c7ebaac4e325a"
      },
      {
        "side": "accept_baseline",
        "sha256": "1a8fd382193bb8d54cce63fa2686cfa0a7cdd4c794875e791530d4d8f878f26d"
      },
      {
        "side": "reject_baseline",
        "sha256": "1a8fd382193bb8d54cce63fa2686cfa0a7cdd4c794875e791530d4d8f878f26d"
      },
      {
        "side": "additional_direct_alias_positive",
        "sha256": "2c5cda92b1cca9af6d155ecca2c5016d94df94951283f20f4fb94218bb8ae2cb"
      }
    ],
    "source_count": 5,
    "lower_selector": "properties::tests::f387_field_control_sites_keep_legacy_and_opaque_facts",
    "lower_assertion_ownership": "Actual old/new OXML Result and residual facts parity. Fixed literal geometry, path, event order, raw declaration values and complete effective namespace maps where namespace-valid. No Native typed or display equality assertion.",
    "Native_selectors": [
      "comparison::tests::protected_formatting_mixed_field_keeps_cached_control",
      "comparison::tests::protected_formatting_field_and_outer_control_keep_separate_ignore_policies"
    ],
    "Native_operands_assertions": "Exact frozen original/edited and A/R baseline literals, real independently captured Field/control consumers, Run/Word/Character modes and original ignore-policy combinations. Both destinations retain actual original openings under original-biased policy. Preserve Q195 held/save/reopen/no-op lifecycle and source-budget gates."
  },
  {
    "row": "retained_old_direct_alias_pair",
    "lower_operands": [
      {
        "side": "original",
        "sha256": "1a8fd382193bb8d54cce63fa2686cfa0a7cdd4c794875e791530d4d8f878f26d"
      },
      {
        "side": "edited",
        "sha256": "2c5cda92b1cca9af6d155ecca2c5016d94df94951283f20f4fb94218bb8ae2cb"
      }
    ],
    "source_count": 2,
    "lower_selector": "properties::tests::f387_field_control_sites_keep_legacy_and_opaque_facts",
    "lower_assertion_ownership": "Actual old/new OXML Result and residual facts parity. Fixed literal geometry, path, event order, raw declaration values and complete effective namespace maps where namespace-valid. No Native typed or display equality assertion.",
    "Native_selectors": [
      "comparison::tests::protected_formatting_field_guard_keeps_opaque_and_qname_facts",
      "comparison::tests::protected_formatting_field_guard_keeps_fragment_domains"
    ],
    "Native_operands_assertions": "Exact original/edited frozen operands and direct_equal literal where supplied. Real paired typed Field and content_metadata consumers, actual read coverage, qualified full namespace contexts and opaque residual before normalization. Typed value normalization is Native-owned. Preserve public policy destinations and original lifecycle/mode controls where required by row."
  },
  {
    "row": "known_only_shadow_alias_positive",
    "lower_operands": [
      {
        "side": "original",
        "sha256": "f6a3eb8374ccd60a8e429cbce2378893f301fdc12557b87cac62222feca7ca54"
      },
      {
        "side": "edited",
        "sha256": "c780c6047718a6616bd3a09e4b7432cd5589c2152ddcbb43ac766d1b41f6ce9f"
      }
    ],
    "source_count": 2,
    "lower_selector": "properties::tests::f387_field_control_sites_keep_legacy_and_opaque_facts",
    "lower_assertion_ownership": "Actual old/new OXML Result and residual facts parity. Fixed literal geometry, path, event order, raw declaration values and complete effective namespace maps where namespace-valid. No Native typed or display equality assertion.",
    "Native_selectors": [
      "comparison::tests::protected_formatting_field_guard_keeps_opaque_and_qname_facts",
      "comparison::tests::protected_formatting_field_guard_keeps_fragment_domains"
    ],
    "Native_operands_assertions": "Exact original/edited frozen operands and direct_equal literal where supplied. Real paired typed Field and content_metadata consumers, actual read coverage, qualified full namespace contexts and opaque residual before normalization. Typed value normalization is Native-owned. Preserve public policy destinations and original lifecycle/mode controls where required by row."
  },
  {
    "row": "opaque_alias_identical_complete_maps_positive",
    "lower_operands": [
      {
        "side": "original",
        "sha256": "058935e3534bb1804a8850859f43b03ac99dc7b1de0235ba948c3be8c66ab6a0"
      },
      {
        "side": "edited",
        "sha256": "0442e48b34f697533992af6fa2606c796a7c1a9a8a6bada8fc10c2ba9d3f1af9"
      }
    ],
    "source_count": 2,
    "lower_selector": "properties::tests::f387_field_control_sites_keep_legacy_and_opaque_facts",
    "lower_assertion_ownership": "Actual old/new OXML Result and residual facts parity. Fixed literal geometry, path, event order, raw declaration values and complete effective namespace maps where namespace-valid. No Native typed or display equality assertion.",
    "Native_selectors": [
      "comparison::tests::protected_formatting_field_guard_keeps_opaque_and_qname_facts",
      "comparison::tests::protected_formatting_field_guard_keeps_fragment_domains"
    ],
    "Native_operands_assertions": "Exact original/edited frozen operands and direct_equal literal where supplied. Real paired typed Field and content_metadata consumers, actual read coverage, qualified full namespace contexts and opaque residual before normalization. Typed value normalization is Native-owned. Preserve public policy destinations and original lifecycle/mode controls where required by row."
  },
  {
    "row": "opaque_qname_context_negative",
    "lower_operands": [
      {
        "side": "original",
        "sha256": "55552dfb5d780f97c7e2c87cc78b1c5f0c2df86e49c635250fbaaa617a0a0137"
      },
      {
        "side": "edited",
        "sha256": "36d40d56aaeecb324ba0208fc37a2133beed90a6bff8b2112edfbdb4fe2cdf52"
      }
    ],
    "source_count": 2,
    "lower_selector": "properties::tests::f387_field_control_sites_keep_legacy_and_opaque_facts",
    "lower_assertion_ownership": "Actual old/new OXML Result and residual facts parity. Fixed literal geometry, path, event order, raw declaration values and complete effective namespace maps where namespace-valid. No Native typed or display equality assertion.",
    "Native_selectors": [
      "comparison::tests::protected_formatting_field_guard_keeps_opaque_and_qname_facts",
      "comparison::tests::protected_formatting_field_guard_keeps_fragment_domains"
    ],
    "Native_operands_assertions": "Exact original/edited frozen operands and direct_equal literal where supplied. Real paired typed Field and content_metadata consumers, actual read coverage, qualified full namespace contexts and opaque residual before normalization. Typed value normalization is Native-owned. Preserve public policy destinations and original lifecycle/mode controls where required by row."
  },
  {
    "row": "opaque_literal_change_negative",
    "lower_operands": [
      {
        "side": "original",
        "sha256": "1a8fd382193bb8d54cce63fa2686cfa0a7cdd4c794875e791530d4d8f878f26d"
      },
      {
        "side": "edited",
        "sha256": "1d2cdb290b0cf0ad1b9d5a2a8a18770a98c0241884a49b078f9a3c84e46e4bf9"
      }
    ],
    "source_count": 2,
    "lower_selector": "properties::tests::f387_field_control_sites_keep_legacy_and_opaque_facts",
    "lower_assertion_ownership": "Actual old/new OXML Result and residual facts parity. Fixed literal geometry, path, event order, raw declaration values and complete effective namespace maps where namespace-valid. No Native typed or display equality assertion.",
    "Native_selectors": [
      "comparison::tests::protected_formatting_field_guard_keeps_opaque_and_qname_facts",
      "comparison::tests::protected_formatting_field_guard_keeps_fragment_domains"
    ],
    "Native_operands_assertions": "Exact original/edited frozen operands and direct_equal literal where supplied. Real paired typed Field and content_metadata consumers, actual read coverage, qualified full namespace contexts and opaque residual before normalization. Typed value normalization is Native-owned. Preserve public policy destinations and original lifecycle/mode controls where required by row."
  },
  {
    "row": "unselected_field_root_negative",
    "lower_operands": [
      {
        "side": "original",
        "sha256": "bfae2fe443bc6bd34b2fc24fdcb2f85ac7c311d6dda96cc9f8d8fab52b084516"
      },
      {
        "side": "edited",
        "sha256": "79c851aba7df3fb78d9f3d22f9e1f7f8364c8a5ce97449e1b1bed7c27119179f"
      }
    ],
    "source_count": 2,
    "lower_selector": "properties::tests::f387_field_control_sites_keep_legacy_and_opaque_facts",
    "lower_assertion_ownership": "Actual old/new OXML Result and residual facts parity. Fixed literal geometry, path, event order, raw declaration values and complete effective namespace maps where namespace-valid. No Native typed or display equality assertion.",
    "Native_selectors": [
      "comparison::tests::protected_formatting_field_guard_keeps_opaque_and_qname_facts",
      "comparison::tests::protected_formatting_field_guard_keeps_fragment_domains"
    ],
    "Native_operands_assertions": "Exact original/edited frozen operands and direct_equal literal where supplied. Real paired typed Field and content_metadata consumers, actual read coverage, qualified full namespace contexts and opaque residual before normalization. Typed value normalization is Native-owned. Preserve public policy destinations and original lifecycle/mode controls where required by row."
  },
  {
    "row": "unselected_content_child_negative",
    "lower_operands": [
      {
        "side": "original",
        "sha256": "f260f47bf80856080f290d27b4f5f4a7d55bc42679efee29b718d06bd11d9d6b"
      },
      {
        "side": "edited",
        "sha256": "38dc90501c344ea3df3379a47efe429c7f87d6ff20b40495159d9cc94b56ee72"
      }
    ],
    "source_count": 2,
    "lower_selector": "properties::tests::f387_field_control_sites_keep_legacy_and_opaque_facts",
    "lower_assertion_ownership": "Actual old/new OXML Result and residual facts parity. Fixed literal geometry, path, event order, raw declaration values and complete effective namespace maps where namespace-valid. No Native typed or display equality assertion.",
    "Native_selectors": [
      "comparison::tests::protected_formatting_field_guard_keeps_opaque_and_qname_facts",
      "comparison::tests::protected_formatting_field_guard_keeps_fragment_domains"
    ],
    "Native_operands_assertions": "Exact original/edited frozen operands and direct_equal literal where supplied. Real paired typed Field and content_metadata consumers, actual read coverage, qualified full namespace contexts and opaque residual before normalization. Typed value normalization is Native-owned. Preserve public policy destinations and original lifecycle/mode controls where required by row."
  },
  {
    "row": "metadata_order_negative",
    "lower_operands": [
      {
        "side": "original",
        "sha256": "ec777b4be38e3654c29407ef35416b8a5d5cd99b68443d9751421aaa378b5ee7"
      },
      {
        "side": "edited",
        "sha256": "ac567e669b2c39dc4e80a4765cfccb0fb5e6da7991e2ea1f7310b6b4404d46d9"
      }
    ],
    "source_count": 2,
    "lower_selector": "properties::tests::f387_field_control_sites_keep_legacy_and_opaque_facts",
    "lower_assertion_ownership": "Actual old/new OXML Result and residual facts parity. Fixed literal geometry, path, event order, raw declaration values and complete effective namespace maps where namespace-valid. No Native typed or display equality assertion.",
    "Native_selectors": [
      "comparison::tests::protected_formatting_field_guard_keeps_opaque_and_qname_facts",
      "comparison::tests::protected_formatting_field_guard_keeps_fragment_domains"
    ],
    "Native_operands_assertions": "Exact original/edited frozen operands and direct_equal literal where supplied. Real paired typed Field and content_metadata consumers, actual read coverage, qualified full namespace contexts and opaque residual before normalization. Typed value normalization is Native-owned. Preserve public policy destinations and original lifecycle/mode controls where required by row."
  },
  {
    "row": "metadata_comment_negative",
    "lower_operands": [
      {
        "side": "original",
        "sha256": "1a8fd382193bb8d54cce63fa2686cfa0a7cdd4c794875e791530d4d8f878f26d"
      },
      {
        "side": "edited",
        "sha256": "67db557b631685c560063b914e7258a2d5f93b72488dc817e1d32ad6c1bb24f2"
      }
    ],
    "source_count": 2,
    "lower_selector": "properties::tests::f387_field_control_sites_keep_legacy_and_opaque_facts",
    "lower_assertion_ownership": "Actual old/new OXML Result and residual facts parity. Fixed literal geometry, path, event order, raw declaration values and complete effective namespace maps where namespace-valid. No Native typed or display equality assertion.",
    "Native_selectors": [
      "comparison::tests::protected_formatting_field_guard_keeps_opaque_and_qname_facts",
      "comparison::tests::protected_formatting_field_guard_keeps_fragment_domains"
    ],
    "Native_operands_assertions": "Exact original/edited frozen operands and direct_equal literal where supplied. Real paired typed Field and content_metadata consumers, actual read coverage, qualified full namespace contexts and opaque residual before normalization. Typed value normalization is Native-owned. Preserve public policy destinations and original lifecycle/mode controls where required by row."
  },
  {
    "row": "metadata_pi_negative",
    "lower_operands": [
      {
        "side": "original",
        "sha256": "1a8fd382193bb8d54cce63fa2686cfa0a7cdd4c794875e791530d4d8f878f26d"
      },
      {
        "side": "edited",
        "sha256": "df34fd0584f9186ff26bcc8628f8eb0793e66bfa2fa6dd8093a6af3076aa5c66"
      }
    ],
    "source_count": 2,
    "lower_selector": "properties::tests::f387_field_control_sites_keep_legacy_and_opaque_facts",
    "lower_assertion_ownership": "Actual old/new OXML Result and residual facts parity. Fixed literal geometry, path, event order, raw declaration values and complete effective namespace maps where namespace-valid. No Native typed or display equality assertion.",
    "Native_selectors": [
      "comparison::tests::protected_formatting_field_guard_keeps_opaque_and_qname_facts",
      "comparison::tests::protected_formatting_field_guard_keeps_fragment_domains"
    ],
    "Native_operands_assertions": "Exact original/edited frozen operands and direct_equal literal where supplied. Real paired typed Field and content_metadata consumers, actual read coverage, qualified full namespace contexts and opaque residual before normalization. Typed value normalization is Native-owned. Preserve public policy destinations and original lifecycle/mode controls where required by row."
  },
  {
    "row": "metadata_absent_empty_negative",
    "lower_operands": [
      {
        "side": "original",
        "sha256": "548ead91ee49e01724d56d6f2147cd20938cc883805e85e31cacee737ab90c52"
      },
      {
        "side": "edited",
        "sha256": "b084b036a6f0d6f8034d30ba0b1a7224096a669619ee5dfa94dc3419427d41a7"
      }
    ],
    "source_count": 2,
    "lower_selector": "properties::tests::f387_field_control_sites_keep_legacy_and_opaque_facts",
    "lower_assertion_ownership": "Actual old/new OXML Result and residual facts parity. Fixed literal geometry, path, event order, raw declaration values and complete effective namespace maps where namespace-valid. No Native typed or display equality assertion.",
    "Native_selectors": [
      "comparison::tests::protected_formatting_field_guard_keeps_opaque_and_qname_facts",
      "comparison::tests::protected_formatting_field_guard_keeps_fragment_domains"
    ],
    "Native_operands_assertions": "Exact original/edited frozen operands and direct_equal literal where supplied. Real paired typed Field and content_metadata consumers, actual read coverage, qualified full namespace contexts and opaque residual before normalization. Typed value normalization is Native-owned. Preserve public policy destinations and original lifecycle/mode controls where required by row."
  },
  {
    "row": "modeled_id_spelling_positive",
    "lower_operands": [
      {
        "side": "original",
        "sha256": "cc68d2286cf297c40ded88d9627c8e07133b248d56c7dd26793789bc3b57b203"
      },
      {
        "side": "edited",
        "sha256": "4122c895c7514d2dd1dc75eb2f751f6f31872a8294abb7958c05a6ee904696da"
      }
    ],
    "source_count": 2,
    "lower_selector": "properties::tests::f387_field_control_sites_keep_legacy_and_opaque_facts",
    "lower_assertion_ownership": "Actual old/new OXML Result and residual facts parity. Fixed literal geometry, path, event order, raw declaration values and complete effective namespace maps where namespace-valid. No Native typed or display equality assertion.",
    "Native_selectors": [
      "comparison::tests::protected_formatting_field_guard_keeps_opaque_and_qname_facts",
      "comparison::tests::protected_formatting_field_guard_keeps_fragment_domains"
    ],
    "Native_operands_assertions": "Exact original/edited frozen operands and direct_equal literal where supplied. Real paired typed Field and content_metadata consumers, actual read coverage, qualified full namespace contexts and opaque residual before normalization. Typed value normalization is Native-owned. Preserve public policy destinations and original lifecycle/mode controls where required by row."
  },
  {
    "row": "foreign_same_local_negative",
    "lower_operands": [
      {
        "side": "original",
        "sha256": "1a8fd382193bb8d54cce63fa2686cfa0a7cdd4c794875e791530d4d8f878f26d"
      },
      {
        "side": "edited",
        "sha256": "836f7da4e4bd1b9756bf9137cb64f6565dcf82818bde2b98d1897195d14de652"
      }
    ],
    "source_count": 2,
    "lower_selector": "properties::tests::f387_field_control_sites_keep_legacy_and_opaque_facts",
    "lower_assertion_ownership": "Actual old/new OXML Result and residual facts parity. Fixed literal geometry, path, event order, raw declaration values and complete effective namespace maps where namespace-valid. No Native typed or display equality assertion.",
    "Native_selectors": [
      "comparison::tests::protected_formatting_field_guard_keeps_opaque_and_qname_facts",
      "comparison::tests::protected_formatting_field_guard_keeps_fragment_domains"
    ],
    "Native_operands_assertions": "Exact original/edited frozen operands and direct_equal literal where supplied. Real paired typed Field and content_metadata consumers, actual read coverage, qualified full namespace contexts and opaque residual before normalization. Typed value normalization is Native-owned. Preserve public policy destinations and original lifecycle/mode controls where required by row."
  },
  {
    "row": "unbound_attribute_legacy_compatibility",
    "lower_operands": [
      {
        "side": "source",
        "sha256": "af13a0ddfa272aac5a4a436f2dd4268c33cdaf967680ef7fa263a762dc2c362a"
      }
    ],
    "source_count": 1,
    "lower_selector": "properties::tests::f387_field_control_sites_keep_legacy_and_opaque_facts",
    "lower_assertion_ownership": "Actual old/new OXML Result and residual facts parity. Fixed literal geometry, path, event order, raw declaration values and complete effective namespace maps where namespace-valid. No Native typed or display equality assertion.",
    "Native_selectors": [
      "comparison::tests::protected_formatting_field_guard_keeps_opaque_and_qname_facts"
    ],
    "Native_operands_assertions": "Preserve actual legacy direct helper compatibility for the frozen unknown prefix without inventing Native modeled-owner admission or claiming a qualified positive. No general XML-parser acceptance substituted for lower behavior."
  },
  {
    "row": "old_attribute_error_before_later_marker",
    "lower_operands": [
      {
        "side": "source",
        "sha256": "44ce501e500d78a51870c68b6bc5ebe80b1dc9f88b8a8cd4bc9b9ae19e1ac4b1"
      }
    ],
    "source_count": 1,
    "lower_selector": "properties::tests::f387_field_control_sites_keep_legacy_and_opaque_facts",
    "lower_assertion_ownership": "Actual old/new OXML Result and residual facts parity. Fixed literal geometry, path, event order, raw declaration values and complete effective namespace maps where namespace-valid. No Native typed or display equality assertion.",
    "Native_selectors": [
      "comparison::tests::protected_formatting_guard_and_snapshot_first_errors"
    ],
    "Native_operands_assertions": "Admit valid actual model first, retain captured display/model state, then use the frozen malformed raw source only at the actual residual/guard seam. Actual old attribute enum and cause must precede the later marker competitor with state unchanged. No admission refusal or setup failure credit."
  },
  {
    "row": "private_site_sensitivities",
    "lower_operands": [],
    "source_count": 0,
    "lower_selector": "properties::tests::f387_field_control_sites_keep_legacy_and_opaque_facts",
    "lower_assertion_ownership": "No lower invocation. Complete row retained in this crosswalk only, never counted as lower execution.",
    "Native_selectors": [
      "comparison::tests::protected_formatting_snapshot_refuses_unproved_control_spans"
    ],
    "Native_operands_assertions": "Real successful SourceSnapshots captured objects and independently selected physical Field/control windows. Apply every frozen private mutation individually, require exact owning Error::Other policy cause and unchanged staged display plus metadata. No constructed Source or inferred owner. Exact new reconciliation API remains prospective."
  },
  {
    "row": "conversion_and_first_error",
    "lower_operands": [],
    "source_count": 0,
    "lower_selector": "properties::tests::f387_field_control_sites_keep_legacy_and_opaque_facts",
    "lower_assertion_ownership": "No lower invocation. Complete row retained in this crosswalk only, never counted as lower execution.",
    "Native_selectors": [
      "comparison::tests::issue425_ordinary_field_result_and_conversion_source_contract",
      "comparison::tests::protected_formatting_guard_and_snapshot_first_errors"
    ],
    "Native_operands_assertions": "Actual admitted nested QUOTE parent and controlled child DATE/TIME conversion, actual GuardItem/FieldConversionWitness source-budget competitor before reconciliation. Preserve original source-budget error and tail with no support credit for old Err. Existing controlled nested positive and full saved/reopened destinations remain. New competing-policy composition still unimplemented."
  },
  {
    "row": "known_tag_form_equivalence",
    "lower_operands": [
      {
        "side": "original",
        "sha256": "efa3c7b9dd40a5be005c6227b426d898cf4d0d10e8103c0491490cea01cb59f6"
      },
      {
        "side": "edited",
        "sha256": "fc36cccda5911428acf83874827e81c1cdc06204d6acfae316c9761f09117641"
      }
    ],
    "source_count": 2,
    "lower_selector": "properties::tests::f387_field_control_sites_keep_legacy_and_opaque_facts",
    "lower_assertion_ownership": "Actual old/new OXML Result and residual facts parity. Fixed literal geometry, path, event order, raw declaration values and complete effective namespace maps where namespace-valid. No Native typed or display equality assertion.",
    "Native_selectors": [
      "comparison::tests::protected_formatting_field_guard_keeps_opaque_and_qname_facts",
      "comparison::tests::protected_formatting_field_guard_keeps_fragment_domains"
    ],
    "Native_operands_assertions": "Exact original/edited frozen operands and direct_equal literal where supplied. Real paired typed Field and content_metadata consumers, actual read coverage, qualified full namespace contexts and opaque residual before normalization. Typed value normalization is Native-owned. Preserve public policy destinations and original lifecycle/mode controls where required by row."
  },
  {
    "row": "modeled_binding_attribute_order_equivalence",
    "lower_operands": [
      {
        "side": "original",
        "sha256": "335767dfca404302d51dcdc64f0f1a7eb410bd8602d098963cb6aa8592e4a703"
      },
      {
        "side": "edited",
        "sha256": "6351cfea5142a976b535d19551b2cbc0215f846b647ff5f5329f2bbd00348629"
      }
    ],
    "source_count": 2,
    "lower_selector": "properties::tests::f387_field_control_sites_keep_legacy_and_opaque_facts",
    "lower_assertion_ownership": "Actual old/new OXML Result and residual facts parity. Fixed literal geometry, path, event order, raw declaration values and complete effective namespace maps where namespace-valid. No Native typed or display equality assertion.",
    "Native_selectors": [
      "comparison::tests::protected_formatting_field_guard_keeps_opaque_and_qname_facts",
      "comparison::tests::protected_formatting_field_guard_keeps_fragment_domains"
    ],
    "Native_operands_assertions": "Exact original/edited frozen operands and direct_equal literal where supplied. Real paired typed Field and content_metadata consumers, actual read coverage, qualified full namespace contexts and opaque residual before normalization. Typed value normalization is Native-owned. Preserve public policy destinations and original lifecycle/mode controls where required by row."
  },
  {
    "row": "opaque_unicode_same_context_positive",
    "lower_operands": [
      {
        "side": "original",
        "sha256": "68b188332f1aad978e75444f23b46405a5f6d7559d51eed43f1948a3928c8bad"
      },
      {
        "side": "edited",
        "sha256": "3817360cf4b3f126c20944b6912f1db07f8b1ec4357ba0259f8a5031470e773e"
      }
    ],
    "source_count": 2,
    "lower_selector": "properties::tests::f387_field_control_sites_keep_legacy_and_opaque_facts",
    "lower_assertion_ownership": "Actual old/new OXML Result and residual facts parity. Fixed literal geometry, path, event order, raw declaration values and complete effective namespace maps where namespace-valid. No Native typed or display equality assertion.",
    "Native_selectors": [
      "comparison::tests::protected_formatting_field_guard_keeps_opaque_and_qname_facts",
      "comparison::tests::protected_formatting_field_guard_keeps_fragment_domains"
    ],
    "Native_operands_assertions": "Exact original/edited frozen operands and direct_equal literal where supplied. Real paired typed Field and content_metadata consumers, actual read coverage, qualified full namespace contexts and opaque residual before normalization. Typed value normalization is Native-owned. Preserve public policy destinations and original lifecycle/mode controls where required by row."
  },
  {
    "row": "opaque_unicode_value_negative",
    "lower_operands": [
      {
        "side": "original",
        "sha256": "68b188332f1aad978e75444f23b46405a5f6d7559d51eed43f1948a3928c8bad"
      },
      {
        "side": "edited",
        "sha256": "1254d2c1a1dfce6359fc6678664ba7bea82f68f2c76af069e5dbf8cc5619eec8"
      }
    ],
    "source_count": 2,
    "lower_selector": "properties::tests::f387_field_control_sites_keep_legacy_and_opaque_facts",
    "lower_assertion_ownership": "Actual old/new OXML Result and residual facts parity. Fixed literal geometry, path, event order, raw declaration values and complete effective namespace maps where namespace-valid. No Native typed or display equality assertion.",
    "Native_selectors": [
      "comparison::tests::protected_formatting_field_guard_keeps_opaque_and_qname_facts",
      "comparison::tests::protected_formatting_field_guard_keeps_fragment_domains"
    ],
    "Native_operands_assertions": "Exact original/edited frozen operands and direct_equal literal where supplied. Real paired typed Field and content_metadata consumers, actual read coverage, qualified full namespace contexts and opaque residual before normalization. Typed value normalization is Native-owned. Preserve public policy destinations and original lifecycle/mode controls where required by row."
  },
  {
    "row": "simple_opaque_partition_retains_core",
    "lower_operands": [
      {
        "side": "original",
        "sha256": "ddbc48a1eb34f07912e0190e727e41b272e1938cccb56e4d36f4e9dcbb30f917"
      },
      {
        "side": "edited",
        "sha256": "c8f9373bf9a12df3401f16c20d2eec0b53b5f99c19837f7e3169ae53743ac449"
      }
    ],
    "source_count": 2,
    "lower_selector": "properties::tests::f387_field_control_sites_keep_legacy_and_opaque_facts",
    "lower_assertion_ownership": "Actual old/new OXML Result and residual facts parity. Fixed literal geometry, path, event order, raw declaration values and complete effective namespace maps where namespace-valid. No Native typed or display equality assertion.",
    "Native_selectors": [
      "comparison::tests::protected_formatting_field_guard_keeps_opaque_and_qname_facts",
      "comparison::tests::protected_formatting_field_guard_keeps_fragment_domains"
    ],
    "Native_operands_assertions": "Exact original/edited frozen operands and direct_equal literal where supplied. Real paired typed Field and content_metadata consumers, actual read coverage, qualified full namespace contexts and opaque residual before normalization. Typed value normalization is Native-owned. Preserve public policy destinations and original lifecycle/mode controls where required by row."
  },
  {
    "row": "partition_coverage_missing_negative",
    "lower_operands": [
      {
        "side": "source_literal_ref",
        "sha256": "ddbc48a1eb34f07912e0190e727e41b272e1938cccb56e4d36f4e9dcbb30f917"
      }
    ],
    "source_count": 1,
    "lower_selector": "properties::tests::f387_field_control_sites_keep_legacy_and_opaque_facts",
    "lower_assertion_ownership": "Actual old/new OXML Result and residual facts parity. Fixed literal geometry, path, event order, raw declaration values and complete effective namespace maps where namespace-valid. No Native typed or display equality assertion.",
    "Native_selectors": [
      "comparison::tests::protected_formatting_snapshot_refuses_unproved_control_spans"
    ],
    "Native_operands_assertions": "Use frozen reference source plus actual successful typed model/read coverage. Remove precisely one modeled coverage path in the owning Native captured object before qualification. Require strict legacy fallback and no Field-control record. Lower source candidate partition is not modeled coverage."
  },
  {
    "row": "partition_nested_control_ownership",
    "lower_operands": [
      {
        "side": "source",
        "sha256": "cd6c2ec7f08b7de800368f4067e9060ac557214c45eadfffe402e0ad9f9bc891"
      }
    ],
    "source_count": 1,
    "lower_selector": "properties::tests::f387_field_control_sites_keep_legacy_and_opaque_facts",
    "lower_assertion_ownership": "Actual old/new OXML Result and residual facts parity. Fixed literal geometry, path, event order, raw declaration values and complete effective namespace maps where namespace-valid. No Native typed or display equality assertion.",
    "Native_selectors": [
      "comparison::tests::protected_formatting_field_guard_keeps_opaque_and_qname_facts",
      "comparison::tests::protected_formatting_field_guard_keeps_fragment_domains",
      "comparison::tests::protected_formatting_field_and_outer_control_keep_separate_ignore_policies"
    ],
    "Native_operands_assertions": "Exact original/edited frozen operands and direct_equal literal where supplied. Real paired typed Field and content_metadata consumers, actual read coverage, qualified full namespace contexts and opaque residual before normalization. Typed value normalization is Native-owned. Preserve public policy destinations and original lifecycle/mode controls where required by row. Distinct actual outer and descendant owners must partition the one maximal opaque source root without stealing descendant metadata into content OPENING, preserve both typed consumers and original-biased A/R publication."
  }
]
```

### Implementation grant boundary

Root authorizes normal implementation of this adopted bridge and its actual test crosswalk in the already claimed F387 worker. Preserve all nine lower production images from checkpoint22 except changes explicitly earned by this private handoff, and preserve all nineteen directed control predicates. Apply only the proved current Root comparison union, then implement the selected private bridge. Carry current Root revision590b into the older worker as provider context, with no F387-owned revision change, no stale4acc transplant and no duplicate lower revision-root capture. All Root F391/F406 tests and source behavior remain exact through the union. Root HLD and shared delivery records remain integrator-owned.

The writer must acknowledge this sole current contract and freeze complete actual signatures/initializers/callers, source preservation, exact fixed literal ownership, actual source/work/error paths and prospective finite commands before requesting the serialized compiler lane. The existing properties candidate may be applied only as its reviewed lower projection, with all Native conjuncts retained. No Source allowance, public getter, new module/file/API, re-recorded hash baseline, compiler/policy/runtime, status, commit or final gate follows from this source-authoring grant. Whole working independent microscope and all scoped/final gates remain required after implementation.

## Q-S961-INT-1504, generated result forests need explicit ordinal origin

Actual capture_result_descendants and tracked_field_result create generated paragraph views over genuine enclosing parser arenas. FOREST-COORDINATES1 authenticates the two consumers and the simple fldData and complex separate-span origins. Adopt explicit private forest and first_child scalar facts produced by those executing constructors and existing enumerations. Preserve None, role-local arena ownership, existing errors, actual work accounting and the separate unresolved revision-result origin obligation. No application before the affected contract is closed.

## Q-S961-INT-1505, generated opening bytes require their own exact rebase

Independent forest contract pass 1 found one defect. Its cited child conversion subtracts opening_added, while a generated result paragraph requires subtraction of its complete actual opening rather than namespace growth alone. Adopt the existing scalar defined by mode, actual generated opening for a forest and actual namespace-only growth for a real owner. Subtract with checked arithmetic before adding the original selected interval base. Reset each extracted real child to real-owner mode. Freeze unequal opening and final-child-bound discriminators and retain pending metadata only after the complete old successful Result. A different affected contract pass must reach zero before this representation is applied.

## Root adoption of bounded forest coordinates after affected pass 2

Different affected contract pass2 reports zero defects, smells and nitpicks at98edaa62fde18b95032e37b51235514e648d3432d5dee091ae8d49df3e0b3193. Root adopts FOREST-COORDINATES2 manifest93ddf0fa41eef6567b48897616ecc62e0d55a0031f92b469f1e8a71da74276a9 for Q1504 and Q1505. The explicit forest and first_child facts and mode-dependent actual opening subtraction close this bounded representation decision. This grants implementation within the existing worker lease, preserving actual producer origins, role-local arenas, checked arithmetic, real-child reset, None and old errors, work accounting and separate revision-result custody. Full exact caller/initializer freeze and source assessment still precede compilation. No lower runtime result is promoted to new upper evidence.

## Q-S961-INT-1506, actual publication and split result producers need their own receipt

P-PUBLICATION-CHAIN1 manifest1c42767234b551bb14c8b3dc86861dfd27b7aa1437c4f050e137af831b829eb9 cites the actual later field_xml publication through synthetic Run and Paragraph, both original and edited complex splits, generated result wrappers and both source captures. A prior comparison-choice observation is a different execution and cannot supply this publication receipt by equal XML. An unconditional actual_field_result_range parse would also violate the existing cached-child condition and N194 first errors.

Root selects the proposed minimal actual publication recorder and sparse split-view continuation for independent affected assessment. Explicitly permit the proposed signature revision of the one new unshipped doc-hidden comparison_source_observed method with its publication mode and distinct Publication result kind, subject to clean contract closure. This is an explicit amendment of the earlier no-additional-API boundary, not an already shipped compatibility change or a second getter. Retain the same two actual old clone steps, model_fields and Publication writer order. Replace only the two selected executing P publications, with no replay, extra getter, Input enrollment, model/XML clone or independent source scan. Every legacy caller retains None or comparison-choice behavior.

Retain actual source slices and generated framing through simple selection and both complex split stages, including repeated head/rPr uses, role-local projected source captures, cached and uncached paths, old complete Results, late pending metadata failures and all real recorder/view/storage work. Forest ordinal facts cannot substitute for this noncontiguous producer recipe. Complete current caller/initializer signatures and directed controls remain required. No source application of this continuation or Cargo is granted until a different affected contract assessment reaches zero.

## Root adoption of complete P publication continuation

Different affected publication-chain contract pass1 reports zero defects, smells and nitpicks at1d32244efa41cf7dee33d2d7638282af9ce21f50de117c5a269a5b7b8a4481a0. Root adopts P-PUBLICATION-CHAIN1 manifest1c42767234b551bb14c8b3dc86861dfd27b7aa1437c4f050e137af831b829eb9 and grants Q1506 implementation within the existing worker lease. This expressly includes the publication mode and distinct result kind on the one new unshipped doc-hidden observation method, with complete false-mode/legacy behavior unchanged.

The actual two selected Publication calls must replace their old writer execution once, preserving both old clone steps, old model_fields admission, UTF8/framing Results and existing work charges. Retain role-local sparse views through both actual split stages and generated result wrappers into each owning source capture. No prior receipt by equality, additional getter, XML/model clone, unconditional N194 interpreter, new Input or Source is allowed. Exact all23 references, enum matches, signatures, initializers and directed actual controls must be frozen and independently assessed before compilation. This contract closure supplies no upper runtime or LOCAL credit.

## Q1542 approved direct physical control-span correction

Root adopts the following bounded direction after independent actual source confirmation1c26ece2 and different direction assessment488a470f0ee46b7197262507329badd3cc0ca08adfff724660e66823f1b2db59 reaches zero defects, smells and nitpicks. The existing token already retains its whole physical span at its pre-removal view. This corrects the implementation of the approved full-owner concordance, without adding a representation, parser, Source allowance, public API or new accepted domain. Immutable direction manifest identity is recorded in run state as64c7d1b3aa425a6635ff6b20a146332e16094e9a0d5f74721b4f4e7a4c4fb1a3. Historical author wording below describes the completed proposal boundary. Implementation still requires an available exclusive writer lease and acknowledgment of this canonical revision. All full Native and final obligations remain.

### Q1542 direct physical full-control correction readiness

READ-ONLY product assessment. No Rust candidate, source or progress edit. Current F387 Source3 comparison is frozen351a37398194d10bb1613cd7c98a7f7ffca4cd341fd4bd7f312d56edf2eeba8a under CORE-CHECKPOINT3 manifest620b8587781ea8493ba07170e0f15e0b50a57f0c298f3939e46e199da7f17891. Independent source finding1c26ece28fee8cf56c9eef62a622fda718b94f39123284b5ff85f56418efbb78 confirms one defect in the earlier immutable Source2. No Native RED is claimed.

#### Minimal correction direction

Retain the existing opening projection and all producer-backed behavior. Only inside producer=None, independently obtain the existing token.source full selection through raw_segments at token.view. Require a nonempty set of forward physical intervals, with every next interval starting exactly at the preceding end. Require its start to agree with the separately proved opening start and its end to cover that opening. Translate both full endpoints by the same checked real-owner rebase already used for the opening, then require the complete range inside the same parser owner and arena. Return that actual complete range as source while keeping the separately mapped opening in opening_sources. Keep existing physical path logic and the later whole-control equality unchanged.

Do not substitute the full span for the producer branch's opening lookup key. Do not change that branch's immutable constructor control proof or opening sources. Do not form a bounding box over discontinuous raw intervals or guess a closing delimiter. No parser, getter, input enrollment, Source allowance, quota or new public/private representation is needed. Existing raw-segment visits and the added contiguity checks require their real work observations.

#### Why removed properties do not require a gap waiver

In immutable Source3 comparison.after.rs11400 through11587, source_without_text_properties first runs its actual old reader over the closed input. At the selected Start it sets token.view to the existing projection_view and initializes source and opening from that same event. At the actual matching End it updates only token.source.end. Only after the complete reader succeeds does it apply identity/property removals and assign the new projection.current_view. The saved token.view is not rewritten to this later edited view.

Therefore a token captured during that executing pass refers to the actual complete pre-removal control. An rPr removed later remains inside that token's original-view full range. Projecting token.source at token.view can recover the genuine whole physical control including that property. Selecting the same numerical range in current_view would be a unit error and is not proposed.

An already edited view is a different case. raw_segments at10404 through10483 follows actual prior views, returns separate physical intervals across deletion gaps, coalesces only truly adjacent raw ranges and refuses an overlapping generic Generated piece. A full selection across a generic removed-rPr gap can therefore remain unavailable as one physical control. The proposed contiguity check must reject it. Knowing a removed length or taking the first and last endpoints is insufficient.

Namespace pieces are the existing expressly distinguished insertion-only transport at10397 through10406. They add no original interval. raw_segments skips only these known Namespace pieces while preserving surrounding real raw intervals. Adjacent original intervals may still coalesce across that known insertion. Arbitrary Generated pieces, reversed ranges, repeated copies, unknown parents and out-of-bounds selections remain strict. This direction does not reinterpret a generated owner as Initial.

#### Actual callable discriminator

Append a bounded case in existing comparison::tests::protected_formatting_snapshot_partitions_input_controls, retaining its old assertions. Use an ordinary main paragraph containing an inline SDT whose actual direct fldSimple result contains one nonempty inner SDT. Give the inner SDT distinct fixed root/content attributes and a Run with actual rPr plus literal text. This is the existing admitted Inline owner grammar, not an invalid block-level Run fixture. Lower content_control.rs1259 through1291 admits fldSimple for Inline and its actual reader at3298 through3310 constructs the existing Field Run. The paragraph captures the real inline SDT, and SourceSnapshots::control at17966 through18014 reaches its SdtContent::Run Field branch and explicitly supplies producer=None. No lower fallback needs to be forced.

Use the existing story_document_with_input and its returned real parser body interval, then SourceSnapshots::body with that actual model/input pair. Do not use the old test's intentional None parser operand for this new positive. Prove ordinary package/read admission, actual inline control and Field kinds, occurrence/association, a bound parser arena and producer.is_none before testing the correction. This rules out a fabricated Field, synthetic Initial or earlier constructor refusal as evidence.

Fix expected physical bounds from independently authored input prefix, complete inner-control literal and opening literal before execution. Add the real returned parser-body base to those authored lengths. Require control_original.source to equal the full inner-control interval, opening_sources to retain only its exact opening, and the two ends to differ for this nonempty owner. Require the actual existing G GuardField qualification to produce its one inner control site with the fixed owner/path, complete scope and payload facts. Its token must retain the pre-removal view even though the successful final metadata view removed the modeled rPr. The old source-only mismatch fails the full-range assertion after setup. No expected bound comes from control_original or a future output.

Retain separate strict helper controls for a generic deleted-range gap and an overlapping Generated piece. Use fresh actual capture or the existing private sparse-view helpers with fixed independently authored ranges. They must show unavailable full-span correspondence, not create positive origin by manually forging a token. A known namespace-only insertion may retain the same original full interval. Preserve the producer-backed existing controls and do not relabel their old qualification as new direct-route evidence.

The direct GuardField and SourceMetadata recursion already traverses SdtContent::Run at14052 through14064, so the actual inline route can reach the ordinary G consumer. Full Native27 and original14/2134/A1-A12/44/Q195, old errors, resource controls, source-bound sensitivities and independent gates remain mandatory. New positive setup or qualification failures must be preserved and classified before repair. No body or compile has been run for this proposal.

#### Ready boundary

READY for Root's next bounded writer grant to author the exact direct-branch correction and this existing-carrier discriminator. No application or runtime permission is inferred. Current Source3 warnings/check epoch remains frozen and independent. END.


## Q1577 adopted bounded diagnostic discriminator

Root adopts the complete bounded source diagnosis and one test-only stage discriminator below after a different direction assessment reports zero defects, zero smells and zero nitpicks in F-X387-Q1577-direction-pass-1.md, SHA473dbb3d22123be81c759bbb650e291ee441b2aeb5e424730262c93915025e7b. Source6 actual batch failure remains preserved. The executed failing predicate is still unknown. This approves probe source authoring and independent preflight only, not a product repair, weakened expected-policy join, changed input or runtime claim. Existing current-source origins, old opaque success/diagnostic expectations, metadata privacy and all full local/final obligations remain binding. A source writer slot and separate exact source/compiler grant are still required. Earlier7617 epochs remain historical, and the worker679d plan stays its acknowledged claim snapshot.

Normal prose authoring only. No code candidate, Rust patch, input or oracle change, compiler, product runtime or automatic continuation is proposed as performed. Governing plan is canonical7617. Frozen worker comparison is `6afc8b6a7401f89a0f16870df8adc6fb782c5cb9caef68e67f662884ea2c174c`. All source citations below refer to that file in the F387 worker unless another path is given.

### Actual frontier

Authenticated Root execution manifest67 `377a0adc846ed19d34486d00631d1f8e4a43e3d27499c9f7c782bae8fdbd6510` and its BODY3 stderr/stdout/child END, disposition and artifact members. CAT/BODY1 and2 passed. BODY3 exited101 after the eight private opaque/QName controls and during the subsequent genuine public comparison at comparison.rs38619. The actual exception is `comparison cannot correlate expected Field source policy`. Six children ended. The other22 children and their11 bodies remain unvisited. No full public support GREEN, semantic OLD RED or later opaque save/reopen credit follows. See the actual packet `.claude/scratch/F-X387-next-native-prep1-20261130/ROOT-DISPOSITION.json` and `BODY-3-CHILD-END.json`.

### What the source proves

The public fixture at38596 onward independently fixes original bold plus opaque original root attribute and edited italic plus changed root attribute. It requires successful comparison, the retained-original-formatting diagnostic, and original opaque payload after save/reopen/accept. The eight earlier cases prove direct guard discrimination and nonmutation, not this paired publisher/reconciliation route. Preserve every fixture byte and these expectations.

The public path reaches reconciliation only after the existing candidate normalization, Field conversion and footnote acceptance checks. It passes the edited expected package and actual Metadata owner/policy pools at1792. Rejection and original package comparison remain later, starting1815. Reconciliation stages all changes before installing expected displays and metadata at8867 onward. A failure here cannot be repaired by rewriting the actual accepted package or by mutating original/rejection expectations. Canonical plan lines682 onward explicitly constrain this to Expected-only acceptance.

The error factory has TWO distinct routes: `pending` immediately returns at8495, or the planning closure returns None and maps it to the same error at8859. Within planning, target pending state, missing indices, incompatible property/domain facts, source interval lookup, scalar coverage and consumption can all return None. Existing stderr has no discriminator between those routes. The panic message alone does not establish that RunProperties8582 was reached, which predicate failed, or that the source record31700 onward is the cause.

Actual physical paired Run handling at31995 keeps the selected sources, computes modeled change and publishes through compared_run_xml_impl plus publish_run_source before recording policy. Changed modeled properties choose EditedModeledOriginalOpaque at32031. The branch current operand is the edited properties, and the receipt records the actual both-role selections and source origins at32042. The producer at32135 onward starts from an edited Run and calls preserve_unmodeled_run_properties before writing the change. That helper at34076 retains original language-extra and revision XML facts. Therefore edited modeled formatting plus original opaque source is the intended split, not an edited opaque payload or blanket original model.

The origin capture at16034 stores the selected actual Run model properties. record_field_run_policy31756 onward resolves current frame RunSources, requires actual qualified role origins, validates frame Arc membership and physical source association, and interns by role/address with actual scope, property presence and slot facts. It records original residual through the lower protected_source_residual call at31889. Failed recording rolls back its new suffix and sets Metadata pending at31970. Missing unqualified origins instead return without fabricating a record. These distinctions must survive diagnosis and repair.

For RunProperties planning at8581, branch property validation is distinct from the desired residual choice. The latter explicitly comes from the original owner at8598. Edited selections create expected claims at8618 and8640. Claims then join the edited physical part hash/range/ordinal against the expected guard indices at8674, validate actual pre-rewrite edited property/residual and selected domain, and require complete direct consumption at8726 onward. Whole-owner source, actual Field origin, per-slot source and raw property payload have different roles. Equal bytes, text, pointer lookup outside the current frame or a raw part hash alone cannot replace these joins.

The visible source is consistent with more than one failure route. In particular a pending record failure and a successful record whose expected join fails yield this identical public exception. No observed counters or stage identifiers in this packet distinguish them. I cannot statically prove the executed failing predicate without inventing actual intermediate values. This is the exact remaining fact, not a recommendation to relax correlation.

### Selected finite discriminator, not yet authorized or implemented

Recommend one cfg(test)-only stage observation in existing comparison.rs, reviewed before application. Reuse the existing F387_GUARD_WORK owner at70/119, without a second TLS, new module, public API or shipping branch. Keep the existing carrier and every assertion unchanged. Numeric/enum stage facts only, never XML, author/date, text or raw properties.

The probe must identify:

1. At the actual late reconcile call, pending Boolean and owner/policy variant counts. A pending failure must additionally name the existing producer site that most recently set pending. Instrument the existing assignments at11770,31701/31711/31721,31975 and33662/33675 with distinct fixed site identifiers, without changing assignment or rollback. Target-local pending observations remain distinct from Metadata pending.
2. For each successful run receipt, fixed publisher identifier, reached branch, two roles, owner indices, typed/raw selection counts and only presence/length/geometry facts. Record no replacement policy and no model clone for logging. Preserve the actual selected model-property comparison, raw property scope and original residual roles.
3. Inside reconcile, set a fixed checkpoint immediately before EACH potentially failing `?` or explicit None condition in target indexing, RunProperties owner/branch validation, selection-to-part conversion, claims/slot lookup, edited precondition checks, domain validation, scalar overlap/coverage, final direct consumption and control stages. Use source-line plus local ordinal tags so two fallible expressions on one line remain distinguishable. Record the last reached checkpoint if the existing closure returns None, or the top-level pending route before its existing Err. Record planning success separately. Do not catch or convert a panic, invent a default Some or suppress a Result.

A monotonically numbered checkpoint and small route/receipt summary are sufficient. No duplicate complete XML scan, Field/Run/package clone, model_source mutation, Source lookup or new getter is needed. Reads are of already executing operands, with short observer borrows ending before substantive calls. The stage observation must not gate production, add allocation policy or overwrite the existing work measurements. Existing Field source occurrence, whole-owner association, publication/current model and raw residual remain unchanged.

Proposed finite request AFTER different probe-source preflight and Root's separate source/compiler grant: one fresh pinned1.97.1 all-features rdocx lib-test no-run build using locked/offline/jobs2, existing exclusive F387 lower target and stack8388608, then one completed positive exact catalogue and one exact BODY for `comparison::tests::protected_formatting_field_guard_keeps_opaque_and_qname_facts`. Build argv is `cargo test -p rdocx --lib --all-features --no-run --locked --offline --jobs 2 --message-format=json`. Authenticate exact manifest_path, lib target/name, test profile, feature set, successful build-finished, copied executable hash and source7109/config30/tool/compiler-environment guards. Reuse existing durable capture practice, not the old binary with new source attribution. Catalogue argv is copied binary plus selector, `--exact --list`. Body argv is copied binary plus selector, `--exact --nocapture --test-threads=1`.

Stop at first unexpected setup/compile/catalogue error. The existing unchanged public assertion may again produce101, which is diagnostic reproduction only. Require the stage records to identify pending versus planning and the exact failed predicate before any repair. Do not continue the other11 bodies or call this a new semantic RED/GREEN. Actual children must all END before any subsequent source change.

### Repair boundary after the discriminator

No source fix is selected now. If the failure is in publication recording, repair the genuine current-frame origin/selection handoff or receipt branch/presence at the real successful publisher, preserving rollback and old errors. If recording succeeds but planning fails, repair the exact source-owned expected join or representation while preserving complete scalar/slot coverage and original opaque residual. A failed required join may not become optional success. If the probe exposes a contract contradiction rather than an implementation error, return that concrete operand conflict for a separate material decision. Do not alter the public success oracle, drop opaque root attributes, borrow another owner, use output text as identity or promote missing model/Source proof.

All original G/P requirements, source-budget and actual copy/work accounting, Native27/14/2134/A1-A12/44/Q195, lower union, independent full working/scoped/HLD and final riders remain pending. The actual Source6 focused partition GREEN and the two completed batch bodies keep their original epochs. END.


## Q1577 actual selected-part frontier

The actual five-child probe epoch ends with exits0,0,0,0,101 and qualified source7109/config30/tool/environment guards. Execution manifest49 c521fadbfe1b3bdc33b738c329979802969de20f90ca7247a8c14e6c8a33059f and different actual assessment4795e4cd preserve the original public failure. Planning receives pending0, two owners and one RunProperties policy. The outer selected-part conversion at baseline8613/2 returns None after its nested slot.input.as_ref succeeds. Neither the current role nor the helper's internal failed predicate is observed. This is diagnostic reproduction only. It does not select a weaker join, a repair or a passing outcome.

Root adopts a bounded refinement of the existing passive diagnostic to resolve precisely that remaining branch. The existing comparison.rs helper field_policy_selected_part at applied8475 and FieldPublicationOrigin::part_range at applied10383 contain the unresolved operations. Observe the actual current role and selection ordinal at the failing call, the actual empty/nonempty piece count, and fixed reason identifiers for the first failed required operation. Separate missing parser owner, missing physical part span, invalid source bounds, checked start/end overflow, final part bounds and output/source discontinuity. Record an actual piece index where applicable. Existing numeric ranges and presence bits may support interpretation, but no XML, text, author, date, namespace or property values are emitted.

Reuse the existing enabled cfg(test) F387GuardWork owner and sequence. The original operand executes once, in its original order. Existing Option propagation, source conversion, loop order, policy coverage, rollback, error and success expectation stay unchanged. An empty fragment list is observed as such, never replaced with a fabricated range. A failed discontinuity is identified without relaxing contiguous ownership. Source domains, resource allowances and publication authority remain unchanged. No extra parser, copied payload, second TLS owner, product callback or public signature is introduced.

The actual source refinement and fixed numeric schema/reason map require a coherent frozen checkpoint and independent affected source assessment. No product repair is authorized by this appendix. A separately granted manual execution retains the same five-child scope, fresh exact library artifact, actual source/config/tool/environment guards, sole catalogue and unchanged opaque/QName body. Stop at the first abnormal prerequisite, preserve incomplete observations and keep every other body unvisited. A repeated101 supplies diagnosis only. Preserve original probe Source1 and epoch1, their actual review and all earlier semantic failures. After the actual predicate is known, reconcile its source-owned representation against the existing full G/P contract and independently assess the affected correction. All original local and final gates remain due.


## Q1598 adopted complete physical-part and transformed-fragment handoff

Root adopts the complete normative revision2 below after different F-X387-part-handoff-contract-pass-1 reports zero defects, smells and nitpicks, SHA3ef714dd2e0a2afbfcd38f62bd789273a2f4de189490d428fb396ab31089e308. This is the current selected correction under Q1577. It supersedes earlier probe-only and no-public-addition restrictions only for the explicitly named additive hidden Rust parser-metadata companion and operation-private piecewise handoff. The existing bytes-only getter, full G/P acceptance, Source permissions, quotas, old error policy and final obligations remain binding. No implementation or passing runtime is inferred. The embedded proposal retains its source epoch and authoring limitations as historical provenance, while its exact interfaces, caller/owner map, costs and controls are now approved requirements. Normal source ownership, independent applied-source assessment and later actual qualification still govern code authoring.

Normal source-only proposal END. No source, candidate, patch, progress, plan, API, target or runtime change occurred. This is one bounded direction under the existing G/P contract, not a second authoritative plan. Different contract assessment and Root adoption must precede implementation. Root selects the additive parser-metadata companion and complete operation-private piecewise mapping described below under prospective Q1598. This revision closes the named materialized-fragment and full-owner-overlap representation gaps at design level. It is not implemented or independently approved. All unchanged provider/caller/error obligations from proposal1 remain binding.

## Bound source and actual frontier

The lower text.rs cited here is8ca74f892fc4f799bb682ec34220a8859226f886547b040ea026638203d01378. The authoritative Root plan is48856bb1ecf2bd6283470bf9d45eec29f0df8e3aae230a40cc7694be3cad9684. Worker branch is work/f-x387-codex, HEADbef4ff6611bfc0061a78ea66673a30f44b55496e. Its comparison.rs is8ca367be4ec42a8efafe43847befd17758fce46983ce685d1ba793d13347c89c, progressc73aab3213b92cf9d9374c0064d82ca3f8fb504c299227ac4cd1a36894fef2e9. All citations in this proposal are to that worker source unless a lower path is explicit. Dirty lower files, upper revision and historical worker plan679d are retained untouched. CURRENT and BACKLOG retain F387 in-progress.

Read the prior missing-span direction, current progress, current contract and actual probe review `.claude/reviews/F-X387-Q1577-probe-execution-pass-2.md`. Actual execution manifest9cc9a7abc35e31f1bf869aef2ff2585d1dcde30b33ed8490613fdc9426c7b870 has five children0/0/0/0/101. The qualified diagnostic observes original role0, typed piece465..477, parser owner284..526 and missing part_span. The failed operation is precisely FieldPublicationOrigin::part_range's self.part_span.as_ref at comparison.rs10673. Later bounds, checked rebase and discontinuity checks remain unvisited. Diagnostic101 is not new semantic RED, support GREEN or a repair result. Preserve the unchanged opaque/QName public success oracle and later diagnostic/save/reopen/accept assertions.

## Selected minimum ordinary handoff

Keep parser and physical coordinates separate. SourceCoordinates at comparison.rs31 already represents a selected-view base plus physical/projected replacement intervals. OriginalBodySource at46 contains only inner XML, owner spans and namespace bindings. Do not overload its parser ranges or source strings with physical authority. Add one explicit private paired operand to the three comparison entry functions. Proposed signatures are snippets, not existing callable APIs:

```rust
// The Arc is the actual shared OPC part, not a copy or content-keyed identity.
// Hash once at its real provider. Coordinates are borrowed for this call.
fn compare_body(
    documents: [(&CT_Document, Option<Range<usize>>); 2],
    location: &str,
    original_source: Option<OriginalBodySource<'_>>,
    edited_source: OriginalBodySource<'_>,
    held: [&HeldRevisions; 2],
    graph_documents: Option<[&Document; 2]>,
    part_inputs: [Option<(&Arc<Vec<u8>>, [u8; 32], &SourceCoordinates)>; 2],
    metadata: &mut Metadata<'_>,
    diagnostics: &mut Vec<ComparisonDiagnostic>,
) -> Result<String>;
```

The exact private transitive signatures are proposed as follows:

```rust
fn compare_story_inner(
    original: &str,
    edited: &str,
    location: &str,
    word_prefix: &str,
    original_bindings: &[(String, String)],
    edited_bindings: &[(String, String)],
    part_inputs: [Option<(&Arc<Vec<u8>>, [u8; 32], &SourceCoordinates)>; 2],
    metadata: &mut Metadata<'_>,
    diagnostics: &mut Vec<ComparisonDiagnostic>,
) -> Result<String>;

fn compare_story_inner_impl(
    original: &str,
    edited: &str,
    location: &str,
    word_prefix: &str,
    original_bindings: &[(String, String)],
    edited_bindings: &[(String, String)],
    part_inputs: [Option<(&Arc<Vec<u8>>, [u8; 32], &SourceCoordinates)>; 2],
    metadata: &mut Metadata<'_>,
    diagnostics: &mut Vec<ComparisonDiagnostic>,
    scan_text_boxes: bool,
) -> Result<String>;
```

Their other operands and meanings stay unchanged. This is not a public method, new type, trait, generic parameter, Source read or registry. Borrow the map only for the synchronous call. Whole parts remain owned by the actual prepared Documents, FootnotePart records or related-story arguments. No complete part copy is allocated for a frame. The operation-private actual part Arc may be retained while that frame or its captured occurrences remain live. Providers carry the actual shared part Arc, once-computed digest and coordinates through recursive calls, so nested owners do not rehash their entire containing part. SourceSnapshots adds an operation-private physical_part: Option<Arc<Vec<u8>>> and seeds/clears it with the four existing transient fields. Part length is actual Arc length. Capture clones only this real Arc when a later physical full-source consumer needs it, never the whole package bytes.

At compare_body19203, immediately before each actual frame.body call, set that role's part_hash, part_len, part_base and part_projection from only its own operand. Explicitly clear all four transient fields and physical_part when absent and between roles. Never retain original projection as edited projection or the reverse. Keep original source capture Result first and edited source capture Result second. Do not clear captured per-owner maps/occurrences belonging to the earlier role. They already hold role/story/path/slot and finalized physical facts. A missing witness stays absent and cannot become optional success in a required conversion. Any metadata arithmetic failure leaves the witness unproved until the existing strict correlation boundary, without preempting an older mandatory source capture error.

The actual execution need is SourceSnapshots::body17737 to insert owner part_origins before capture_field_occurrence16906 computes the physical Field interval. That interval then travels through field_metadata_origin16823 and FieldPublicationOrigin34296. Do not retrofit a whole-part interval into the final publication constructor. Do not borrow normalized guard frames15147 as authority for the earlier comparison frame. Hash equality, pointer identity, location text and field ordinal do not supply the missing selection.

## Exact production caller and provider census

| Actual boundary | Proposed physical operand and source of its coordinate witness |
|---|---|
| Main compare_body1526 | The actual prepared original_xml and edited_xml at1405, after existing input preparation and relationship remapping. Reuse the ranges returned by the main_body_source calls at1499/1500. Those same qualified ranges are how extract_body_inner at38783 selects its borrowed view. Use their starts and empty projections, independently per role. No pointer subtraction or string search. Preserve the existing source-reading call order and errors. |
| Main ignore-TextBox compare_story_inner1484 | The same whole parts and actual main-body ranges, independently per role. The selected body is initially an untransformed view. Its later mask operation must provide the producer receipt described below. |
| compare_story_part2744 | Actual whole original/edited UTF8 part strings from2715. Each role's root_inner_range at2728 selects its view. Digest each whole input once before dispatching owners and pass the scalar facts onward. Do not use the story label as a part lookup. |
| compare_owned_story2843 | The same whole part facts from compare_story_part. Checked base is actual owner span.start plus that owner's element_inner_range.start. Original and edited owner spans and opening lengths are independent. Owner order/index correlates existing models, not byte positions by itself. Existing shell checks still precede the recursive call. |
| Footnote reconciliation7831 | Existing FootnotePart l/r, actual l.xml/r.xml and left_owner.inner/right_owner.inner. These are qualified whole-part and owner-inner ranges already obtained by the owning reader. Hash those actual returned whole-part bytes once per role, reuse across common normal owners. No extra package read or new footnote ID inference. |
| compare_story_inner2892 to impl | Forward the paired borrowed witness unchanged, alongside the actual source/bindings. This forwarding is an added operand of an existing substantive helper, not a new forwarding wrapper. |
| Nested textbox compare_story_inner2973 | Compose each actual selected text_box_span.start with that role's actual txbxContent inner.start. Parent-to-child selection is a real source slice, not a parser offset. Keep each role's scope and qualified host path. Checked restriction of the current projection must prove the selected child is raw before handing it on. |
| Masked recursive impl2940 and2996 | Supply the exact receipt of each role's actual mask_text_box_subtrees call, rebased into the parent's projected coordinate axis and physical part axis. Never pass the original unmasked base with an empty map to the masked String. |
| Impl compare_body3034 | Forward its current exact paired selected-view witness. The parser ranges from story_document_with_input stay separate and continue to describe only that executing wrapper/read. |
| Paired textbox impl38136 | This is another real production impl caller, not a test. It needs the RunSource and namespace-extraction handoff below. Both default preflight SourceSnapshots at38066/38067 must receive the same current part witness before their body calls, in the same old left/read then right/read order. |

There are two production compare_body calls,1526 and3034. There are five compare_story_inner call sites,1484/2744/2843/2973/7831, one forwarding impl call2892, two masked impl recursion sites2940/2996 and the independent paired-host impl call38136. No production caller is exempted because it is nested. The five direct compare_body test calls43475/43884/44404/57521/57985 also need an explicit new operand. Tests that intentionally have no package/parser witness keep None and retain strict negative scope. Genuine package tests must supply their existing actual whole XML/ranges rather than manufacture a default span. This proposal does not alter those tests or invent positive proof for their existing None parser operands.

## Mask producer receipt and its exact limitation

mask_text_box_subtrees3153 already selects actual host spans through text_box_spans and text_box_host_spans, writes each real marker at the selected span and performs the old replacements in reverse order. Its current returned String and preserved-host Vec discard the replacement geometry. The existing guard_mask_coordinates15372 reconstructs ranges with extra source/output scans. Do not invoke that extra scanner solely to recover comparison provenance, and do not borrow a different guard invocation's map.

Propose one optional private output operand on the existing substantive mask producer:

```rust
fn mask_text_box_subtrees(
    xml: &str,
    word_prefix: &str,
    marker_local: &str,
    coordinates: Option<&mut Vec<(Range<usize>, Range<usize>)>>,
) -> Result<(String, Vec<String>)>;
```

The old output pair and old Result remain unchanged. Only after all old work succeeds, publish an ordered receipt from the already selected input spans and lengths of the actual marker strings used by those replacements. Maintain checked cumulative displacement in forward span order for the output coordinates. Physical ranges refer to the actual parent input. Projected ranges refer to the actual returned masked view. Rebase both axes through the incoming witness, not through marker text or private index values. Marker content is Generated and is never original Source. Existing unrelated callers pass None. Both actual original and edited mask calls are real consumers of this geometry, with independent receipts. There is no new parse or full XML copy for the receipt.

The selected-fragment exclusion at16919 remains strict, but a physical whole-Field identity no longer requires its entire executing view to be affine. The complete piecewise representation and both converters below replace that assumption together. A Field containing an authenticated mask has a physical whole-owner envelope and a different executing parser window. A selected fragment crossing a generated or replaced interval still cannot become original contiguous source. This is a bounded representation extension, not a fallback, optional join or new accepted parser grammar.

## Paired-host current projection is a separate necessary carrier

project_paired_textboxes37890 obtains Raw hosts at37910 and Typed hosts at37970 from RunSource.scoped slot ranges, closes each through source_child, discovers admitted txbxContent intervals and copies inner strings38060. Neither RunSource16188 nor those copied strings retains physical-part coordinates. The default preflight snapshots and recursive call cannot be repaired by supplying graph_documents or by setting a parser owner to a part interval.

Select an operation-private field on the existing RunSource:

```rust
part_source: Option<(Arc<Vec<u8>>, [u8; 32], Vec<(Range<usize>, Range<usize>)>)>
```

It retains the actual part Arc, a digest and ordered raw-piece metadata for that exact scoped RunSource. Arc retention does not copy XML or mint Source authority. It retains no builder, global lookup or model-persistent fact. The existing Documents already keep these actual parts alive throughout comparison. Its two actual consumers are the Raw host and Typed drawing-host branches of project_paired_textboxes. The two preflight captures and the recursive publisher consume the derived textbox-inner witness from the same branch. No role or origin is inferred from a copied CT_R.

Populate it in SourceSnapshots::capture_run_source16692 only after its existing RunSource::capture succeeds, using the current role's actual owner part origin and the actual selected run span. RunSource::capture already records the real namespace insertion position16286, raw/scoped strings and their actual lengths. Describe that producer as raw prefix, namespace-only generated insertion and raw suffix, not a uniform growth shift through the inserted bytes. Record actual mapping arithmetic, metadata visits and retained capacity. Existing derived clones copy this private fact only through the actual source-preserving clone path and count those copies. A rewritten source that cannot preserve its map invalidates it monotonically.

The paired branches' source_child calls must request the already substantive source_child_observed4311 namespace producer to return physical coordinate metadata alongside its current FieldView/OwnerCoordinates outputs. The exact proposed private signature is:

```rust
fn source_child_observed(
    parent: &str,
    span: Range<usize>,
    observation: Option<SourceChildObservationRequest<'_>>,
    part_source: Option<(&Arc<Vec<u8>>, [u8; 32], &[(Range<usize>, Range<usize>)])>,
) -> Result<(
    String,
    Option<usize>,
    Option<NativeParserCoordinates>,
    Option<Vec<(Range<usize>, Range<usize>)>>,
)>;
```

The actual part Arc and digest remain carried with the caller's proven source. Each new pair is an actual physical part interval and its equal-length output interval in the returned closed child view. This is a raw-piece recipe in actual output order, not a SourceCoordinates replacement map. Repeated/backward physical copies remain distinct. Generated or namespace-only output gaps have no raw pair. Existing direct callers are source_child4308, the two field_source_metadata calls11914/11927, SourceSnapshots::child_source16640 and the directed test39880. They pass None for this independent new operand, preserve their existing active FieldView/OwnerCoordinates request and destructure or discard only the new fourth result. The two real paired-host calls37943/37976 instead invoke this substantive producer with their actual source.part_source and retain its fourth result. Existing source_child compatibility callers retain their current String facade and old semantics. No other direct source_child_observed caller exists in the inspected source.

The mask signature has eight call sites excluding its definition. Comparison sites2938/2939/2994/2995 consume the real new receipt. normalized_package10356 and guard_story_owners15419 also request their own actual receipt for current guard captures. normalized_story_part15523 and test48216 pass None. Existing guard_mask_coordinates reads stay untouched in this bounded proposal, so this does not silently change a guard's reader/error/work order. The new maps come from the actual producer, not those retained compatibility scans. Proposed private output is the additional optional ordered raw-piece result shown above, supplied only with the actual RunSource part_source operand. It is not an affine SourceCoordinates map for a repeated materialization. Namespace insertion must be represented at its actual executing-event insertion point, with the same raw-prefix/generated-namespace/raw-suffix equation already used by the sparse Field projection. Return only after old successful source_child output. Do not clone the returned String or reparse it to infer mapping. Existing FieldView and parser-coordinate meanings and all old errors stay unchanged. Full actual caller/initializer migration is required before compile, not an invented current fourth result.

The admitted textbox intervals from policy_textbox_intervals37758 and actual left_inner/right_inner ranges then select raw descendants in that returned coordinate view. Restrict the raw-piece recipe to the exact selected body interval and require complete output coverage, forward contiguous physical intervals and no Generated gap. Only after that substantive check may the recursive body receive SourceCoordinates with the actual physical first byte as base and an empty replacement map. Thus a multi-piece materialized RunSource is not falsely represented by one affine base. A body that crosses noncontiguous or repeated-backward pieces stays unproved. Existing ordinary mask receipts still use SourceCoordinates in their own distinct physical/projected axes. No new authority comes from policy_textbox_intervals' path label, source length or already allocated copied content. Both preflight SourceSnapshots and the actual recursive comparison receive the independently derived same-role witness. Shared-host significant-fact checks38100 and actual recursive Result/leaf restoration/ID rollback38149 onward remain in their old order.

## Selected additive lower parser-metadata companion

Root explicitly selects one additive doc-hidden public parser-metadata API in the existing lower text.rs. This changes the Rust API surface and requires the F387 HLD and SemVer disclosure. It is not a public Source input, capability, permission or new product file. The existing public getter28571, its return type, bytes, errors, conditional grammar and asymptotic old work remain unchanged.

The concrete proposed public output records are:

```rust
#[doc(hidden)]
pub struct FieldRunSourceObservation {
    pub field_run: usize,
    pub source_len: usize,
    pub source: FieldProducerReceipt,
    pub fragments: Vec<Option<Vec<(Range<usize>, Range<usize>)>>>,
}

impl CT_P {
    #[doc(hidden)]
    pub fn field_source_run_fragments_observed_at(
        &self,
        run_idx: usize,
    ) -> Result<Option<(usize, PhysicalRunSources, FieldRunSourceObservation)>>;

    fn field_source_run_fragments_in(
        &self,
        run_idx: usize,
        observation: Option<&mut FieldRunSourceObservation>,
    ) -> Result<Option<(usize, PhysicalRunSources)>>;
}
```

field_run is the relative index of the actual first Field selected by the existing find_map in28580, retained by enumerate at that same selection. It is not a guessed owner index. source_len is the actual selected raw group length. The old getter calls this one substantive shared producer with observation=None. The new companion owns initialization/finalization of its output and calls it once with Some. Both consume the same real field_span_at -> selected parsed Field -> field_span_parts -> Outside/Field validation -> materialization path. No generic flag framework, second getter, second parse, second copy or forwarding-only new layer is introduced. In the None mode no observation Vec, recorder, receipt or input snapshot is allocated.

Each fragments[i] pair is source range relative to that actual raw group and output range relative to the actual returned fragment. The outer Some/None pattern mirrors the returned bytes. One concrete public observation record is sufficient, without a second fragment wrapper type. Copy order and repeated ranges are retained. These source ranges need not be monotone or unique: shared run shells and rPr may be copied more than once by the old producer. Do not deduplicate them or turn source order into authority. Each output interval must be exactly the span written by that particular old extend_from_slice.

The existing materialize_field_span_observed21565 and assemble_field_source21538 are the substantive execution owners. Extend their private signatures with an optional materialization output borrow. Proposed exact additional operands are:

```rust
fn materialize_field_span_observed(
    raw: &[u8],
    ranges: &[Range<usize>],
    producer: Option<(&Arc<Mutex<FieldProducerRecorder>>, usize)>,
    copies: Option<&mut Vec<(Range<usize>, Range<usize>)>>,
) -> Result<(Vec<u8>, Option<usize>)>;

fn assemble_field_source(
    parts: &[&[u8]],
    copies: Option<(&[Range<usize>], &mut Vec<(Range<usize>, Range<usize>)>)>,
) -> Result<Vec<u8>>;
```

Keep range validation and checked total byte sum in their old order. At the actual existing copy loop, the optional borrow receives the corresponding already validated range and the actual output length before/after that one copy. Publish only after the whole old operation succeeds. Existing producer-bearing callers receive the same selected ranges as today, with no payload replay. The companion does not add a second materialized-fragment frame: its actual copy pairs are already the complete raw-group-to-output receipt. It passes None as the materializer producer operand, just as the old getter does, and joins the actual copy pairs to the single completed raw-group source frame retained below. FieldSpanPart::materialize_source21560 and the existing callers20487/20803 pass None. All existing materialize_field_span_observed callers21561/28924/39849/40368 pass None for the added output, preserving their prior recorder operand. Only the new observed getter uses Some. No old path gains a new refusal or receipt allocation.

For an actual completed constructor, initialize one FieldProducerRecorder from the selected Field binding's already populated constructor holder. Reuse the substantive current producer_source_frame12735 logic for the selected raw group's source frame. That same private method is already used at28923 before actual shared-span detachment/materialization, so this is an existing raw-group recipe operation, not an invented original range. The companion never calls comparison_source_observed a second time. Its source receipt final_frame denotes this actual raw-group source frame, not an invented concatenation of the returned fragments. The receipt retains the existing final_frame/complete meaning for this source frame. Each fragment separately requires its complete actual copy partition and exact produced length. No redundant fragment-frame copy of the same relation is retained.

To share that operation without constructing a fresh model_fields budget admission, change only the private producer_source_frame operand from &WordOperationWork to &Arc<Mutex<FieldProducerRecorder>>. Its constructor/frame ownership, upgrade, complete and produced-length checks are unchanged. Each old caller obtains work.producer.as_ref at exactly its old point and calls only when Some, preserving the original early None and counters. The eight shipping callers are28653/28923/29746/29789/30084/30190/30233/30249. Seven existing test calls40365/40719/40832/41042/41134/41224/41327 migrate to the same actual recorder. The companion is the new real second producer consumer. No new wrapper remains merely to forward an old work argument.

Missing/incomplete constructor or missing group source frame produces incomplete metadata alongside the same old successful bytes. It does not mint a default input, raise a new earlier Result or turn a required upper join optional. An old materialization error remains that exact error, before any returned observation. All attempted observation allocation/holder work before it is still measured.

In upper SourceSnapshots::paragraph18183 replace just that one actual bytes-producing getter call with the companion. The preliminary coverage checks17954/18028, diagnostic-only17925/17931, other consumers28405/29265/37276 and all old lower getter consumers stay on the old API. Retain the returned field_run association to the exact current paragraph Field object. Require its already captured Field occurrence, role/story/path/slot, original parser arena/constructor context and current real part witness. Join receipt input descriptors through that captured same-call constructor route, never by equal XML, input index alone or address as authority. A Raw group may extend outside the selected Field's own window, so use the actual enclosing parser arena from that captured constructor, not the narrower Field owner as a guessed group base.

For each Some fragment, the completed source receipt gives original executing-input coordinates for the raw group, and that fragment's actual copy pairs give the raw-group-to-output partition. Compose to an ordered raw-piece vector for RunSource, preserving repeated original intervals and unmapped generated ranges. SourceCoordinates alone cannot encode these repeated materialized copies and must not be used as their substitute. Compose those actual relations with the paragraph's physical witness. The generated paragraph opening/closing at18193 remain generated framing. Capture its RunSource.part_source only from that composition, including any repeated or noncontiguous raw pieces. Then the paired Raw/Typed hosts select real raw descendants through the already executing source_child receipt. A selected textbox body must lie on one genuinely contiguous ordered original interval after all composition. A group association, matching bytes or equal coverage does not satisfy that requirement. Unknown constructor/role, unavailable group source frame, generated overlap, repeated-shell crossing or noncontiguous selected body remains an actual required-join failure, with the original owning error boundary and no success fallback.

## Complete whole-owner and piecewise selected-range representation

Use one new private immutable operation record in existing comparison.rs, shared by the two actual G/P converters and their full-source consumer:

```rust
struct FieldPartProjection {
    coordinates: SourceCoordinates,
    view_len: usize,
    physical_owner: Range<usize>,
    part_len: usize,
    part_hash: [u8; 32],
}
```

coordinates.0 is the actual projected-view coordinate of the selected Field's first source byte, not its parser offset or physical part start. Each range pair is a producer-authenticated physical/projected replacement, including zero-length physical namespace insertion. The record retains no XML, Source map, model, builder or process identity. Add part_projection: Option<Arc<FieldPartProjection>> to FieldSourceOccurrence16560, FieldMetadataOrigin10576 and FieldPublicationOrigin10628. The occurrence alone also keeps physical_part: Option<Arc<Vec<u8>>> from its actual provider, so the full physical window can be borrowed later without a second XML copy. Existing part_span/hash stay derived consistency facts from this same record, never independent authority. Parser owner stays in NativeParserCoordinates/FieldPublicationOrigin.parser_owner with its original meaning.

Construct this record during the actual capture_field_occurrence16906 from the current role's known part, selected view bounds and complete successful transformation receipt. The physical whole-owner envelope is proved by both raw boundary anchors plus the complete ordered producer transcript inside them. Its physical_owner is not reused as parser_owner. The complete actual executing source window remains the independent view_len interval. The original source bytes are borrowed from physical_part only after this association is established. A replacement fully inside the Field may change length but does not erase the physical Field's boundary identity. Every touched replacement must be fully owned by the selected envelope in both axes. A start/end strictly inside Generated content or a partially intersected replacement cannot establish a full owner. Namespace-only inserted intervals are distinguishable from replaced original host intervals. An empty physical interval contributes no original bytes.

Checked envelope conversion maps the two raw endpoints using the accumulated real displacement at each endpoint. It verifies ordered nonoverlapping physical and projected replacement ranges, actual source/output extents, consistent gaps and both results within the real part. It does not assume equal physical/parser lengths. Complete producer association comes first. Raw-gap byte agreement is an after-association consistency check on the already captured input/output, never a way to discover or choose the association. Only the actual producer's mask/namespace intervals authorize non-raw spans. The generated bytes are those of its actual successful output, not arbitrary data supplied later.

The exact private method consumers become:

```rust
impl FieldPartProjection {
    fn selected_range(&self, view: Range<usize>) -> Option<Range<usize>>;
}

impl FieldPublicationOrigin {
    fn part_range(&self, source: Range<usize>) -> Option<Range<usize>>;
}

fn field_guard_part_range(
    observation: &GuardFieldObservation,
    source: Range<usize>,
) -> Option<Range<usize>>;
```

selected_range performs substantive checked piecewise conversion. It is not a forwarding facade. source must be inside the executing view. It may cross adjacent raw segments only if their original intervals are ordered and physically contiguous. Any nonempty intersection with a Generated/replaced interval, unproved gap, repeated-backward piece or discontinuity returns None. Do not bridge the physical bytes replaced by a mask just because both endpoints exist. FieldPublicationOrigin::part_range first preserves its old parser-owner bounds checks, subtracts the actual parser-owner start and then invokes this required projection. field_guard_part_range receives offsets already relative to occurrence.source and invokes the same required projection. Both require physical_owner and part/hash consistency. A missing projection is not optional success, and the old affine addition is not retained as a bypass for transformed or incomplete metadata. Directed existing synthetic origins must explicitly provide a genuine fixture projection or remain negative.

Full-owner consumers are different from selected-fragment consumers. At comparison.rs9932 retain exact whole physical extent and digest checks, but compare transported[extent] with the actual current.occurrence.physical_part[physical_owner], after that current occurrence has been independently associated through the actual resolved parser/part witness. The executing current.source may contain authenticated masks, so it is no longer incorrectly required to equal unmasked physical bytes. Instead require its complete physical-to-view transcript, exact raw gaps and actual generated/replaced output intervals to cover that executing source. This is a second mandatory check, not a semantic-only substitute. No raw byte outside the actual mask/namespace transformations may disappear from the full source postcondition.

SourceMetadata/FieldSourceMetadata's original full residual and scalar coverage remain required. Source-backed expected and actual G/P records retain their own source/path/role/namespace and whole-window agreement. Only the old already-authorized textbox ignore/mask transform is projected out at its authenticated intervals. The old successful producer restores the actual preserved original hosts, and existing unselected/ignored host postconditions still decide their policy. A changed opaque root attribute, foreign attribute, nontext child, unknown subtree, QName binding or non-ignored host cannot be excused by the presence of a piecewise map. Do not normalize a new raw difference into a passing metadata comparison. The postcondition is physical whole-window agreement plus actual transform agreement plus the existing full G/P residual/scalar policy.

Nested results17469 must inherit the actual outer part Arc/hash and same projected-axis transcript. The result's base is the outer projected owner base plus its actual selected result interval, not physical_owner.start plus a parser offset. Generated paragraph framing remains outside the original view. Restrict the transcript through the same real selected result operation. SourceSnapshots.part_origins continues to store projected-view bases until the final piecewise conversion, preventing a mixture of physical and projected axes. Nested tables/cells/controls use their existing actual child-source and namespace-producer handbacks, not field-slot arithmetic.

The one production occurrence constructor17006 owns the new map/part Arc. field_metadata_origin16823 clones the map Arc, not a second XML/map buffer. Its association checks remain first. Prepared-result rebinding17538 carries that same actual occurrence only after its existing original/prepared structural tests. bind_field_clone18913/18939 preserves the entire new occurrence/map/physical-part fact only through the old genuine clone checks. FieldCloneBinding retains the previous full value. Reverse restoration19054/19057 restores/removes that complete prior state. The single FieldPublicationOrigin constructor34296 clones the actual map Arc. qualify_control_sites13283/13293 also requires projection consistency alongside existing role/story/path/slot/hash/span checks. Its map agreement is consistency after the actual producer association, never provenance from equal maps. No new source token or duplicate constructor capture is introduced.

Guard captures must seed the same actual part Arc and the actual current mask-producer receipt, rather than create an independently scanned provenance map. Existing normalized_package10356 and guard_story_owners15419 already own the actual mask call. They may request its receipt and keep their old guard_mask_coordinates scan in place until its diagnostic/error/work applicability is separately proved redundant. The new origin never borrows a different guard frame. normalized_story_part15523 and its projection semantics remain unchanged. GuardSource's actual physical provider is its existing Document.package.get_part_shared on the same supplied owner after its old get_part success, not owner-string guessing.

## Actual part ownership and unchanged caller extension

Use existing OpcPackage::get_part_shared at oxml-opc/src/package.rs1181. It performs the same deterministic lookup as get_part1175 and returns the actual stored Arc<Vec<u8>>. Main inputs at1405, both compare_story_part provider sites1308/1567 and compare_footnote_parts7702 have the real owning Documents and resolved names. Acquire/clone only after their corresponding old part lookup/UTF8/owner checks succeed. Add the paired borrowed part operand to the private compare_story_part and compare_owned_story signatures as needed, so their old byte/string parameters still drive the same old parse/Result. No new package parse or read grant is introduced. Existing missing-part and comment-shell paths, including unwrap_or_default in the existing comment preflight1309, remain their old semantic behavior before a new witness can be demanded. Never replace that old error with an eager new get_part_shared unwrap. If the old path succeeds without a real part, its new required map is simply unavailable at the existing correlation boundary.

The once-computed hash is from those actual shared bytes, independently per role. All source copies already performed by FootnotePart remain their original semantic input. The part Arc is acquired from the same actual resolved successful provider, not from String equality with FootnotePart.xml. No full-part Vec clone is needed. Keep all proposal1 caller rows, the two compare_body production sites, five inner sites, both masked recursion sites and paired impl38136. All new fields/enum/initializer/direct test constructions must be enumerated before applying a Rust candidate.

## Exact additional private provider signatures and accounting table

The existing caller table remains effective with actual shared parts. The additional private signatures are:

```rust
fn compare_story_part(
    original: &[u8],
    edited: &[u8],
    story: &StoryPart,
    part_inputs: [Option<&Arc<Vec<u8>>>; 2],
    metadata: &mut Metadata<'_>,
    diagnostics: &mut Vec<ComparisonDiagnostic>,
) -> Result<Vec<u8>>;

fn compare_owned_story(
    original: &str,
    edited: &str,
    original_root: Range<usize>,
    edited_root: Range<usize>,
    owner_local: &str,
    story: &StoryPart,
    word_prefix: &str,
    original_bindings: &[(String, String)],
    edited_bindings: &[(String, String)],
    part_inputs: [Option<(&Arc<Vec<u8>>, [u8; 32], &SourceCoordinates)>; 2],
    metadata: &mut Metadata<'_>,
    diagnostics: &mut Vec<ComparisonDiagnostic>,
) -> Result<String>;
```

compare_story_part computes each digest once from the actual shared operand after its old root/scope checks, then passes owned local SourceCoordinates by borrow to each sequential owner call. The temporary root coordinates have actual part origin zero before selecting the root range. Owner and textbox inner selections rebase that current view, not the parser wrapper. compare_footnote_parts needs no signature change because both owning Documents are already operands. Its two FootnotePart Results and existing shell/normal-owner checks stay first. A real part Arc is retained only from that successful selected provider. The later owner loop reuses the same per-role digest.

| Executing owner | Additional actual cost and observation | Bound and failure behavior |
|---|---|---|
| Actual part providers1405/1308/1567/7702 | Hash actual whole part bytes once per selected role/part, actual Arc clone/get count | No whole-part Vec copy or Source read. Count byte visits even on a later old error. No background all-part scan. |
| Mask producer3153 | Emit one interval pair per actual successful replacement, actual pair-vector len/capacity and arithmetic visits | O(actual hosts), no additional XML scan/copy. None allocates no receipt. Failed old mask publishes no receipt. |
| SourceSnapshots role seeding19203/19208 | Actual map copy/move visits and retained capacities, actual Arc clones and scalar storage | Role state explicitly replaced, no original/edited cross-contamination. New maps remain operation-private. |
| Lower companion/common getter28571 and actual assembler21538/21565 | Existing parse/range/copy work once, source-frame/holder/recorder work, actual copy-pair pushes and capacity growth | Old getter None path keeps old asymptotic work and zero new receipt allocation. Companion adds O(actual constructor descriptors plus copied ranges), no second parse/copy or quota credit. |
| RunSource normal/fragment capture16692/18183 | Actual raw-piece construction/composition visits, retained pair capacity, Arc clone count | Metadata follows old successful bytes. Repeated pieces counted repeatedly. Missing proof stays missing. |
| Source-child producer4311 | Actual interval restriction, namespace insertion mapping and output raw-pair allocation | Same old XML producer once. Count attempts/storage before later error. No output String clone. |
| Field occurrence16906 | Whole-envelope proof visits, actual FieldPartProjection allocation and Arc references, actual part Arc retention | No physical payload copy. Full part is retained only by existing operation ownership. Map bytes/capacity and source-window borrow visits are reported separately. |
| Both selected-range converters8466/10639 | Actual piece/replace-range visits and checked arithmetic attempts | O(receipt pieces actually visited), including short-circuit failure. No guessed constant marker or synthetic zero. |
| Full extent/raw check9932 and residual readers | Actual full physical window and transform-consistency byte visits plus the existing residual/scalar work | Full raw authority remains actual part bytes. No semantic-only equality. Do not double label already measured original residual parsing as new Source work. |
| Prepared rebind17538, clone18913 and rollback19054 | Actual map/part Arc copies, old owned path/map clones and capacity where allocated | Arc ref copy is not a payload copy but is not zero work. Restores the exact full previous value. No independent origin capture or retained builder. |

Use the current F387GuardWork owner and existing lower producer work owners, with explicitly named extra numeric fields where the old fields do not describe these operations. Preserve the old fixed observation protocols and existing expected tuples. Record attempted/completed scalar counts, source/map visits, copied/retained metadata components and actual Vec capacities. No BTreeMap capacity or exact allocator-overhead claim is introduced. Overflow invalidates the observation, not the old product Result. Any resource input still reaches the same old Source/parse budget and refusal boundary. This proposal grants no larger allowance.

The precise source compatibility disclosure replaces the current plan risk sentence at comparison plan line293 saying no signature addition. The old public CT_P getter remains exact, and one additive doc-hidden parser-metadata companion plus its one concrete observation record is selected. HLD03 describes the shared actual producer and private lifetime, HLD04 the raw/generated/physical-window distinction, HLD10 the additive Rust metadata API and unchanged Native/Python/CLI semantics, HLD12 the discriminators and real cost units, and HLD14 the adopted scope/readiness. Root must apply only those owned intent hunks. SemVer/API/package/compatibility riders must explicitly include this addition. It is not a public Source acquisition or permission API and is not yet shipping completion.

### Decisive additional material and regression cases

Preserve every original27/14/2134/A1-A12/44/Q195 input, label, oracle and pending body. Add only discriminating existing-carrier controls:

1. Old bytes-only getter and new companion on the same genuine parsed shared Begin/End and mixed-result group. Require identical coverage/Some-None pattern/bytes/old Result, while only the new call has the real copy recipe. Fixed authored ranges must include repeated shell/rPr copies and a noncontiguous outside fragment. Actual original assembly count remains one per materialization, not one per observation.
2. Actual returned fragment output partitions must equal the executed copied range lengths. Require unchanged None on unadmitted/bounded/tampered group, exact malformed old errors, no incomplete group receipt or copy partition positive, and actual field_run anchor to the current captured Field. Different constructor with the same XML or same coordinates is negative. No external receipt or input ID qualifies a source.
3. Whole Field before, after and enclosing a mask with unequal physical/replacement lengths, both roles. Physical whole-owner envelopes stay exact while parser/view lengths differ. Typed rPr/control source outside the replaced host maps and supports the original public success. A selected fragment touching the marker/replaced interval, partially crossing an envelope, or spanning noncontiguous raw pieces is negative. Check both publication and guard converter outputs and the full physical/raw/transform postcondition.
4. Paired Raw/Typed textbox bodies inside genuine outside-run materializations. Prove complete contiguous raw inner-body coverage from the returned actual copy recipe, source_child namespace insertion and actual admitted inner interval. Use unequal openings and sibling positions. Generated paragraph shell and repeated raw run shell do not become body origin. Wrong role/slot/part and stale map are negative.
5. Nested Field result containing a mask and another Field, table/cell/control owners, original/edited unequal part lengths, real clone/rebind/rollback and a second comparison. Assert actual physical span/hash/source, parser owner and original opaque residual separately. Existing exact public success, diagnostics, save/reopen and both A/R destinations remain required.
6. None/zero/one/many receipt cases and first-error/copy-work controls. Old bytes-only API must allocate no new receipt, active companion must count real repeated work and retained metadata, and failure prefix work must not disappear. No output-learned expected literals or allocator-calibrated exact capacities.

These are prospective OLD/FIXED discriminators, not current results. Existing probe2 remains diagnostic101 with all later11 bodies unvisited. If implementation reveals a concrete source-frame association absent even from the real shared-span detachment route28923, retain the original input/Result and report that exact missing operand before changing grammar, Source or the oracle. It is not permission to synthesize a constructor or weaken a required join.

## Error, work, lifetime and acceptance rules

Keep the two real old SourceSnapshots body capture Results in their current order19203/19208. The new per-role scalar/coordinate setup performs no Source read or model parse. New checked metadata failures may not replace earlier parser, namespace, held/shell or resource errors. Keep source_frames push19229/pop19242 and field-policy rollback19246, plus paired textbox temporary leaf/ID/current-story restoration38127 onward. No observation window or cfg(test) flag controls whether provenance exists. No partial new map escapes a failed producer.

Hash only the real selected providers' whole part bytes, once per actual part/role acquisition. Report those byte visits even though they are not Source reads. Report actual map construction/composition/restriction visits, checked arithmetic/probes, lengths/capacities, clone bytes and temporary/retained metadata components separately. A SourceCoordinates Vec has real capacity. A HashMap retains logical len and its actual capacity units, not invented exact allocator bucket bytes. Charge RunSource clone copies and per-frame copied maps at their actual sites. Existing Source-budget propagation and parse/read order are unchanged, with no new allowance or quota. None remains inactive only for genuinely unavailable metadata, never a way to turn a required correlation into success.

The operation-private RunSource field lives with the existing actual captured owner and its explicitly derived clones, through synchronous recursive calls and rollback. No borrowed raw source outlives its actual part/owner. No guard frame, TLS registry, previous comparison or equal-content part supplies the association. SourceSnapshots' nested result frame17469 must continue to inherit its actual outer occurrence's digest/span and current role's length, with generated paragraph framing kept separate from original result coordinates.

Directed controls required before claiming closure:

- Unchanged opaque/QName public comparison after its original eight private controls, then its exact diagnostics, save/reopen and Accept checks. Its existing101 is preserved and no expectation changes.
- Unequal main document/body openings, preceding siblings, both roles and unrelated package parts with equal bytes. Assert source-derived physical intervals and parser intervals separately.
- Header/footer root, comment/endnote owner and common normal footnote owner with distinct root/owner opening lengths, nested table/cell/control and nested result owners. Assert actual part digest/length, role/story/path/slot and strict later joins, not span presence alone.
- Two textbox hosts with unequal physical and marker lengths. Prove raw Fields before and after each replacement map correctly in both roles. Whole-Field envelopes crossing a completely authenticated replacement remain positive. Selected fragments crossing that replacement or generated marker remain strict negative under the explicit piecewise representation.
- Real paired Raw and Typed drawing textbox routes, namespace growth before the host and unequal txbxContent openings. Both preflight facts and the actual recursive publication must use the same actual source receipt. Save/reopen and both policy destinations retain literal owner/opaque assertions.
- Actual shared-Field outside-fragment case must distinguish contiguous source from multi-piece materialization. The new same-operation companion must provide its actual source/fragment recipe. Missing or incomplete receipt remains a strict negative, never a positive. No fallback to equal bytes or default ranges.
- Missing/stale role witness, mismatched part length/hash, original-to-edited projection leakage, checked overflow, range leaving owner/part, overlapping replacement, noncontiguous selected pieces, held revisions, failed old captures, clone rollback and second comparison. Preserve the existing exact first error and input/held atomicity.
- Zero/one/many masks/owners, repeated nested captures and actual transient storage/copy counters. No numerical expected allowance or timing conclusion is inferred from this source analysis.

Full Native27/14/2134/A1-A12/44/Q195, all11 later unvisited bodies, Source/resource, union, sensitivity, HLD, independent working/scoped/LOCAL and final gates remain due. No source writer lease or implementation is claimed. Root should route this complete bounded successor for different contract assessment. The selected additive parser-metadata API and private piecewise mechanism require explicit canonical adoption before any Rust application. No hidden hard gap is relabelled final debt or successful support. END.


## INT adoption of Q1696 canonical control correspondence, revision 2

Root selects the complete mechanism below after genuinely independent changed-contract pass2 reports zero defects, zero smells and zero nitpicks. Author is f407_changed_contract3 and reviewer is Root. Original proposal and the nonzero first pass remain preserved. Q1698 and Q1699 are closed at design level only. Status remains approved and every prior requirement remains binding except the older direct-only control-cell assumptions expressly replaced by this exact cached-owner correspondence. The existing HLD impact file list remains the implementation work list, including current owner, canonical metadata and actual work intent before gates. No product implementation, runtime GREEN, LOCAL or final acceptance is inferred.

The embedded proposal is the exact reviewed29668-byte mechanism65c94944. Its earlier authorship and future-approval language records that proposal boundary. This adoption selects its rules without claiming an unperformed source gate. The worker must acknowledge this current canonical revision before its separately granted implementation.

# Q1696 canonical control correspondence, proposal 2

Normal design-only proposal. This is separate from the sealed readonly handover and independent causal review. No implementation, source candidate, runtime, mechanism approval or claimed GREEN. Root must adopt any chosen mechanism into the sole F387 plan and obtain genuine changed-contract review before a product source lease.

Authority is canonical F387 plan6d0 and current Source28 comparison98f82b62. The independent causal pass `.claude/reviews/F-X387-Q1696-metadata-correspondence-causal-pass-1.md` reports one existing Q1696 defect. Its earliest dynamic qualification gate remains unknown. The necessary downstream metadata closure below does not claim to identify that earliest gate.

All comparison.rs citations refer to the frozen F387 worker. The readonly packet MANIFEST and its three members remain unchanged. Original proposal61b9776e and proposal manifest7db6ff9c remain immutable. This successor closes independently reviewed Q1698 and Q1699 under Root adoption of the explicit recommendations. Pass1 found two defects, zero smells and zero nitpicks. No new review or approval is claimed.

## Selected direction and rejected partial repair

Preserve the existing aggregate metadata facts and exactly one existing canonical cell per actual control. Retain an authenticated correspondence from every actual enclosing cached-result Field owner of that control to this destination. Every display representation retains its own local domain. Only the canonical metadata update uses the original aggregate domain.

A single root-site owner exception is insufficient. Cached guards are compared recursively at14411-14420. A cached qualified site without its own metadata record becomes pending at16636-16654. Accordingly the proposal includes both exact logical-owner binding and collection-time canonical-cell binding for every actual display representation. It does not make a cached metadata tuple out of the default at16630, duplicate facts, or suppress pending merely because a parent exists.

No path-prefix direct match, receipt by equal bytes, owner-path rewrite, parser replay, extra getter, new Source constructor, allowance increase or independent recursive content-metadata tree. Existing physical and modeled proof must establish the correspondence before it can supply a direct match.

## Existing sources and concrete private carriers

Only comparison.rs changes are proposed. No public API, module, generic, trait, feature flag or forwarding framework. Keep ordinary producer signatures and old Results. Extend existing same-walk capture and existing control qualification/collection/reconciliation bodies.

Use two concrete private records in that existing module because the two lifetimes differ. These are proposed names and contracts, not available APIs.

1. `FieldControlLogicalOwner` owns `source: Arc<FieldSourceMetadata>`, `physical_part: Arc<Vec<u8>>`, `record: usize`, and `domain: Vec<(u8, usize)>`. The Arc retains the actual already captured child projection, origin, constructor receipt and parser data. The record selects its actual control proof. The domain is local to that exact Field result. The physical_part is an Arc clone of the actual existing occurrence physical_part, retained with the evidence rather than reacquired later. It retains no Field pointer, borrowed model or copied XML.
2. `FieldControlCanonicalCell` owns `source: Arc<FieldSourceMetadata>`, `physical_part: Arc<Vec<u8>>`, `record: usize`, `domain: Vec<(u8, usize)>`, `cursor: usize`, `width: usize`, and `cell: usize`. It is filled only after SourceMetadata has created the existing actual aggregate facts. The enclosing GuardItem supplies item identity. No default cell or prospective cursor is valid.

Extend FieldMetadataGuardSite at11105 with `logical_owners: Vec<FieldControlLogicalOwner>` and `canonical_cell: Option<FieldControlCanonicalCell>`. Existing address/domain/record/pieces retain their meanings. No old aggregate field is overwritten to look like the child. The owners vector is needed for real depth greater than one, where an intermediate cached Field and its deeper child can both legitimately publish the same physical control from different result domains. One selected innermost owner would silently lose intermediate callers.

The canonical cell is not populated during source scanning. It cannot manufacture metadata. The existing direct sites continue to have their ordinary metadata record, and the canonical destination is bound from that record during collection. A missing canonical correspondence leaves the original pending/refusal behavior. New carrier fields are ignored by GuardField equality itself. Existing display and metadata equality remain substantive.

## Same-running-reader local-domain production

The existing Field display reader begins at14964. Its field-state stack currently stores actual typed key, phase, instruction child ordinal and result child ordinal. Extend each entry with an optional result-domain base consisting of current domain depth and current parent container ordinal. Set it at actual fldSimple result entry, or at the already validated complex separate event15545. Do not set it at a complex begin that precedes instruction containers.

At actual sdt observation15606, retain a temporary vector of active result-owner keys and their local domains. Include only actual eligible entries in the current field-state stack, keeping existing phase eligibility and typed parent/child correspondence. The keys only select operation-local captures during qualification. They are not retained as authority after collection.

For each active result owner, take the existing domain suffix beginning at its saved depth and checked-subtract the saved parent ordinal from the first component ordinal. Preserve every subsequent component. This rebases the actual traversal ordinal, rather than parsing a residual string or guessing a relative path. The generated root paragraph is excluded consistently with source_child_observed4720-4760. A surrounding sdt before the Field result belongs to the aggregate domain but not that Field's local domain. A prior sibling container affects the aggregate ordinal but not the local ordinal. Both differences need directed tests.

If an owner has no valid base, retain no proposed logical binding for it. Do not change the old scanner's supported flag, old Result or aggregate site. Observe added traversal, stack capacity and temporary domain storage where they actually occur. Instruction-only owners do not acquire cached-result policy permission.

## Authenticating the exact owner and physical control

Keep all current root qualification at14585-14855, including complete display source, real original token, parser path/start/end, one match per record, actual node.field, modeled property agreement, typed/physical lineage equality and maximal-partition coverage. New bindings are committed only with that same whole successful qualification. They do not salvage a failed aggregate qualification.

For each temporary active result owner, select its existing sources.fields Arc, actual occurrence, association and model coverage using the actual stack key. Check the complete existing origin-to-occurrence/association obligations from14585-14615 for that owner, including requested snapshot role, story, exact owner path, slot, result ancestors, bounds, parent scope, physical part projection and hash. Require nonpending projection, complete actual constructor receipt and real parser arena. Do not treat an absent receipt as ordinary Source permission. Preserve producer validation already performed by prepare_producer12218 and the exact constructor input descriptor checks12227-12243.

The actual typed containment comes from the same active Field stack and actual selected control node, not owner-path ancestry. Root and nested occurrences must retain the same actual physical_part Arc by Arc::ptr_eq, with matching underlying part length/hash, same story and parser arena in that snapshot. Their per-Field projections are separately validated against their own occurrence and origin. Whole FieldPartProjection equality or Arc pointer equality for the projections is forbidden as a root-to-child qualification condition. Retain actual local parser owner/bounds and real enclosing result ownership. Do not require parser path prefix as an invented substitute. Complex Fields can span sibling runs.

Build a temporary exact-original index once for each actually encountered owner from that owner's existing record.controls and projection.control_original(token). Use the complete FieldControlOriginal path, source interval and opening_sources as the key. This is a metadata walk over existing captured constructor evidence, not a new XML scan or source reconstruction. Duplicate original keys make that owner ineligible. Every index construction and receipt/path visit is measured, including failed attempts. It must not be rebuilt per control.

Match the aggregate original at14646 to exactly one entry in that owner's index. Require the same original path, full source interval and ordered opening-source ranges, the actual parser arena, and actual modeled ownership. Require the selected owner record's control payload, computed with the actual selected control model, to equal all four existing pieces. Mere equal payload does not supply the earlier ownership or constructor checks.

Only then retain the owner's metadata Arc, physical-part Arc, actual record index and actual local domain. Missing, foreign, duplicate, pending or mismatched data adds no owner binding. Preserve the original site and old failure order. No borrowed key escapes the same-operation capture. Each site has at most one binding for a particular actual owner identity. A duplicate conflicting local domain invalidates that proposed correspondence rather than selecting one by traversal order.

This source establishes that the inputs and constructor projections exist as carrier types. It does not establish that every current cached candidate passes these gates in the nested runtime. If later runtime still declines an earlier existing gate, that actual frontier must be diagnosed separately. No promise that these downstream checks alone make current Mixed GREEN.

## Canonical cell collection and all display representations

SourceMetadata::run13675 continues to write only its current direct modeled Field records. Its qualified_channels12909 keeps the legacy remainder, every original four-piece payload and aggregate control-domain unchanged. No cached record is inserted into that facts vector.

After that real SourceMetadata::body result exists, collection at16570-16683 must build one operation-local canonical correspondence table for the current GuardItem. Populate it only from actual direct metadata.field_records and metadata.field_control_records plus the matching qualified root site's original control proof. Each entry retains the actual canonical source Arc, record, domain, cursor, width and cell. Its identity also retains the already proven logical-owner bindings. A physical interval or hash alone is not a table key granting authority.

Walk the actual existing GuardProjection field_keys/root/result routes. For each qualified site, join to exactly one canonical entry using its genuine complete original proof and its exact authenticated logical owner. The actual route selects a representation, not Source permission. Keep the canonical site's existing source, aggregate domain and payload intact. Bind each matched site's canonical_cell and retain its own local site.domain for display atom addressing. Multiple cached representations may point to the same real cell.

For a cached guard lacking a direct metadata.field_records entry, this verified per-site correspondence replaces only the specific missing-control-destination condition. Do not clear other pending reasons, invent core field metadata, overwrite the observation's source origin or change the default tuple into authority. Require every qualified control in that cached representation to have the canonical correspondence. Otherwise retain its old pending outcome. The observation must continue to retain the actual child source_metadata for child display/source validation.

This requires splitting reconciliation's use of metadata_record: existing run/core obligations keep their current actual observation meaning, while control metadata cursor/width/cell come from the validated site.canonical_cell. Do not copy the root tuple wholesale into the child observation, because its run/source intervals are different. Existing collection control_metadata_records may remain for ordinary sites, but new cached control consumers must use the explicit canonical binding. Full caller census must cover both reads before code freezes.

No omitted cached display is accepted because the root display already changed. Every indexed qualified representation is replaced. A representation whose proof is incomplete remains a refusal, including the preexisting target.pending gate9181. The proposal must not mark such a guard clean by finding only one successful sibling.

## Reconciliation and conflict cardinality

Keep the current physical index and its real source validation9220-9251. It still indexes each actual qualified display representation. Validate canonical correspondence without relabeling that representation's owner/parser/source. The original root exact-owner route9710 remains first and unchanged in meaning.

A nested direct match is additional exact proof, not an ancestor exception. First apply the fixed Q1698 role rule below. Then the actual selected edited claim must match one authenticated logical owner retained for that site. Compare exact owner path, slot, part span, story and physical part hash, independently validate the claim and retained owner projections against their respective executing origins, require identical selected physical intervals under Q1699, and require the exact local domain. Do not require whole projection equality across executing views. Constructor and retained input identity remain substantive. No role is rewritten or ignored before the endpoint checks.

Display replacements use each representation's unchanged site.domain and actual Control atom owner. Metadata replacement uses only canonical_cell.domain/cursor/width/cell and complete old four-piece payload. Verify the old actual cell against that canonical tuple. Never use the child's local domain to format an aggregate metadata cell. Leave every nonpayload core fact unchanged.

Keep direct true, representations greater than zero and cells.len equal one as three separate obligations. The set key remains actual GuardItem/cell. Multiple genuine representations of that cell are expected. Distinct cells for the selected physical claim remain a refusal. No equality-based cell deduplication.

Retain staged mutation9818 onward and current conflict behavior. Repeated claims may share one canonical destination only if existing source/policy identity and proposed replacement agree. Conflicting replacements retain refusal before commit. Do not silently choose the first claim or collapse root and nested claim ownership by equal bytes.

## Q1698 fixed edited-publication to inspection role rule

This is a fixed private call-boundary rule, not a configurable map, generic role conversion or arbitrary association exception. The sole reconcile_field_expected_policy call1946 receives edited_package constructed from the actual edited Document at1876. guard_source_body_at16499 constructs inspection snapshots with Default input_role0. record_field_control_policy34675 separately creates original publication role0 and edited publication role1. Reconciliation consumes only the edited member of that pair to identify this expected edited-package destination.

Before any logical nonrole match or new canonical correspondence can supply direct permission, require all of the following in this order after the preexisting policy/owner lookup and old pair checks:

1. Original publisher input_role equals0 and original.association.role equals0. Edited publisher input_role equals1 and edited.association.role equals1. The existing story and paired-domain equality and owner membership/constructor checks remain. An input_role/association.role disagreement is not repaired by this adapter.
2. Each root and cached inspection binding must have source.projection.origin.role equal0, actual occurrence.input_role equal0, actual association.0 equal0 and actual capturing snapshots.input_role equal0. At producer these are compared to each other as well as to the literal required inspection0. A role1 inspection snapshot must not qualify merely because all of its internal roles agree.
3. The bridge and canonical destination must belong to that sole edited-package inspection and selected story/physical input. Root and cached retained physical Arc identity is established inside that inspection. The edited publisher's own part hash and selected physical control intervals must equal the inspection binding's actual part identity and selected intervals. The selected edited claim remains tied to its actual owner receipt and current operation. An original-side control cannot be substituted because its bytes happen to match.
4. Only after those fixed endpoint checks compare the nonrole owner descriptor for exact logical correspondence. The permitted cross-domain pair is exactly edited-publication1 with edited-package-inspection0. It does not admit original-publication0 as an edited destination, inspection1, or a caller-supplied role mapping. Neither retained origin is rewritten. No broader producer or ordinary snapshot role contract changes.

This adds explicit validation to the nested control-correspondence admission path. It must not eagerly reject an unrelated ordinary owner or reorder an old writer failure. Failed endpoints provide no new binding/direct permission, leaving the existing pending/correlation refusal. Existing run/core policy branches retain their current contract. The actual current source does not already implement these new endpoint checks.

## Q1699 physical identity and distinct per-Field views

The exact shared object is FieldSourceOccurrence.physical_part, type Option<Arc<Vec<u8>>> at17925. Both actual occurrences must contain it. Root/cached Arc::ptr_eq is checked while both occurrences are live, then actual Arc clones are retained in their concrete owner and canonical carriers so lifetime does not depend on a dropped SourceSnapshots map. This shares the existing immutable input allocation and never copies XML or calls a package getter again.

FieldPartProjection11116 is different: coordinates, view_len, physical_owner and view_hash describe an individual executing Field view. capture_field_occurrence18649 creates that view's map from its own bounds and source slice. capture_result_descendants19262 carries the same physical_part/hash and establishes a differently based child view. Therefore root and child view_len, coordinates, physical_owner, view_hash and projection Arc identity are deliberately not compared for equality.

Validate each view independently. Its origin/occurrence association must already agree under the existing constructor/parser checks. Require map.view_len equal its own occurrence.source.len, map.physical_owner equal its own occurrence.part_span, map.part_hash equal its own occurrence.part_hash, and map.part_len equal retained physical_part.len. The origin's retained projection must match that same occurrence's projection, not its parent's projection. The actual executing-view association is inherited only from the already completed capture and its view_agrees check18681. No second view_agrees scan, hash scan, source getter or recapture is introduced. The two maps must have the same underlying physical length/hash and each actual parser must retain the same genuine arena, while their own parser owner ranges and mapped spans remain independently bounded.

For each constructor-authenticated FieldControlOriginal, use precisely the existing control-index coordinate convention9220-9251 and FieldPublicationOrigin::part_range11619:

- Check its full source start/end and each ordered opening_sources interval lie within that owner's actual parser.owner, with checked subtraction. Let local interval be source.start minus parser.owner.start through source.end minus parser.owner.start.
- Call that owner's existing FieldPartProjection::selected_range(local interval), not capture or masked_coordinates. selected_range11322 checks view bounds, masked/generated overlap, monotone transform, physical_owner and part_len. This is a metadata-transform traversal over the existing coordinate vector, not an XML read.
- Map full control and every ordered source-opening interval through each owner separately. Require identical full physical intervals and identical ordered physical opening intervals. Empty, overflowed, generated-overlap, out-of-view or otherwise unmappable evidence does not bind. Preserve the existing constructor's exact opening decomposition. Do not merge/reorder pieces or use just a containing hull to gain permission.
- At reconciliation the edited publisher association's own part_range maps its authenticated source intervals by the same convention. Require those physical intervals to equal the retained canonical correspondence. The fixed role rule precedes logical direct admission, but no role transformation changes these coordinates.

No equality of independently materialized view bytes supplies permission. A shared hash alone is insufficient. Actual same-inspection physical Arc identity, real matching constructor control proof, actual typed result ownership, independent map validation and exact mapped intervals are all required. A foreign Arc with equal bytes fails the producer proof. A different legitimate child map succeeds when its own actual coordinates map the selected control to the same authenticated input interval.

Bind intervals while existing constructor evidence is available. Retain metadata/source Arcs and actual physical Arcs through site copies, SourceMetadata consumption and staged reconciliation. No raw pointer or borrowed map escapes. Map intervals can be recomputed from those retained maps and receipts at a consuming validation boundary, with every visit counted, rather than storing an unvalidated numeric shortcut. Any retained physical interval vector introduced during implementation requires explicit capacity and clone accounting under the same unchanged budget.

Failure ordering is additive and local: first preserve all current old reader/writer Results and aggregate qualification. Then attempt the new owner evidence. A missing or mismatched per-Field view cannot invalidate an otherwise old-valid root site, replace its old cell or manufacture child authority. It supplies no new correspondence. The canonical-cell collector still refuses a cached qualified representation with no complete destination. Reconciliation preserves pending, strict direct proof, representations, one cell, old-cell verification and stage-before-commit. No retry or fallback may transform an old failure into success through role or map substitution.

Concrete implementation boundary: extend existing display/qualification/collection bodies in comparison.rs and call existing selected_range for both actual owners plus existing publisher part_range when consuming an edited claim. No new public callable, new getter or shared forwarding layer. Census must additionally cover these existing helpers and their call frequency. Every new interval mapping counts its actual coordinate entries visited, ordered opening intervals, checked-bound visits, any temporary Vec capacity, physical Arc clone and failed prefix. Existing part_projection_visits and part_source_arc_copies semantics remain real producer observations, not assumed work derived from final counts.

## Lifetime, costs and caller closure

Actual metadata and physical-part Arc clones retain existing immutable captured evidence and the same input allocation after temporary source-faithful models are dropped. They do not allocate another XML buffer. All added owner vectors, local-domain vectors and per-site canonical bindings are owned. Drop transient owner indexes after qualification and collection tables after collection. No raw model pointer, temporary field key or borrowed parser crosses that boundary.

Worst-case added owner-domain work is proportional to actual selected controls times actual enclosing Field result depth, plus the existing original-control metadata indexed once for each encountered owner. It is not declared zero or hidden behind selected XML bytes. No allowance is raised. Existing resource gates can therefore reject a genuinely excessive case under unchanged limits.

Use existing F387GuardWork units where their definitions match: model visits, receipt visits, path entries, Arc copies and metadata context storage. Charge actual Vec/HashMap capacity deltas, actual cloned domain lengths and capacities, Arc clones at every producer/collector/site clone, and failed-prefix allocations. Account larger struct elements at their real vector growth. Add a distinct numeric counter only if an existing unit cannot express the observation, with a full initializer/reset/read census and independent review. No exact allocator or RSS assertion.

Mandatory caller/initializer census: FieldDisplayControlObservation sole literal14088/15606 and every stack destructure14964-15869, FieldMetadataGuardSite11105/14754 and every clone, qualified_channels12909, SourceMetadata::run13675, GuardProjection::run16320, guard_source_body qualification/collection16570-16683, field_policy_guard_refs8828, control index9220, direct match9710, canonical old-cell comparison9769, stage commit9818 and all existing test helpers constructing these values. GuardField equality14411 remains semantically unchanged. The ordinary SourceMetadata public signature and result order stay unchanged.

## Fixed discriminating qualification

1. Preserve the original nested Mixed input, all original ordered three-run/two-control diagnostics and both Accept/Reject plus save/reopen assertions. No fixture padding or changed expected value. It must reach and complete its original lifecycle tail.
2. Actual captured root, intermediate cached and deep cached owners of the same control must patch every qualified display while producing exactly one unchanged-position aggregate cell. Check original core remainder, aggregate domain, cursor/width and cell count before/after. An extra independent nested facts vector fails this test.
3. Genuine local-domain fixtures include a preceding sibling sdt before the nested Field, a containing sdt around that Field, and two cached depths. The claimed local domain must be literal source-derived expected geometry. Aggregate-domain copying and innermost-only ownership fail these partners.
4. Begin from real captured evidence for negative controls. Missing/pending constructor, foreign parser arena, wrong role/story/owner/slot/part/hash/projection, incomplete coverage, wrong local domain and an equal-byte foreign owner cannot create correspondence or direct permission. Preserve original aggregate facts and atomic refusal. No handcrafted all-true Source.
5. Two different actual cells or conflicting replacements for one cell must refuse atomically. Multiple actual display representations of the same canonical cell must succeed only with matching exact proof. Identical XML bytes are not a deduplication oracle.
6. Preserve all ten prior applicable functional passes, original public five/fourcell/opaque/work1/work2 inputs, prefix error order and shared body/control/cell behavior. Ordinary direct Field, source-less None, ignore options and safe fully-qualified exceptions keep existing Results. Source28 diagnostics must return exact permanent inverse before strict/scoped gates.
7. Role controls must distinguish a real original publisher0 plus edited publisher1 pair with inspection0 success from inspection1, wrong original1, wrong edited0 and each association/input-role disagreement. A self-consistent foreign role is insufficient. Verify no retained role changes and no permission from an original-side equal-byte source.
8. A real cached constructor view whose view_len, coordinates, physical_owner and view_hash differ from its aggregate parent must bind when exact selected physical intervals agree. Foreign physical Arc with equal bytes, wrong hash/length, parent projection substituted for child, unmappable mask crossing, reversed/overflowed bounds and opening-interval mismatch must not bind. Preserve the original aggregate facts/cell and old refusal priority. These tests must begin with genuine captures and prove that the distinguishing different-view geometry is actually present.
9. Resource controls must cover successful and later-failed correspondence, depth and control-count growth, clone/capacity accounting, no new getter/parser/source input and unchanged allowances. Actual fixed input work remains pending until runtime, not inferred from source.

These are proposed discriminators, not performed tests. Applied source review and a finite affected native run follow only after changed-contract approval and actual code freeze. Full LOCAL, scoped, union and final riders remain pending. This note selects a reviewable mechanism and explicitly preserves the unresolved earliest dynamic gate. It does not authorize implementation.


## INT adoption of Q1709 physical concordance and Q1710 capture context

Genuine independent mechanism contract pass1 reports0 defects,0 smells and0 nitpicks. INT adopts the following exact helper/caller closure and selected physical-node mechanism after the separate causal pass2 established both defects. This appendix supersedes earlier pending-adoption language only for these bounded corrections. The old physical fields-nonempty suggestion in the capture-context note is expressly not selected. The complete local observed-control depth mechanism, exact unit disposition and whole-Vec lifetime census below are normative. Existing semantic active, Results, proof/namespace ownership, Source and allowances remain unchanged. Implementation, current source/resource qualification, cleanup, HLD, full working/scoped/LOCAL and final riders remain pending.

# Source32 proposed existing capture-context API and caller closure

This is a readonly concrete recommendation, not a source edit or an approved mechanism. Preserve original MANIFEST.json and its three members unchanged. Source citations name Source32 comparison5e382. The recommendation preserves package bytes, roles, parser/part/hash/maps, assertions and all prior capture labels except the two mismatched healthy-policy inputs identified in the causal notes.

Change only the existing private test helper signature at43229 to f387_q1682_capture(document: &Document, role: usize, story: &str) -> SourceSnapshots, and its real initializer at43237 to story.to_owned. The producer receives the actual operation context before body capture. Do not edit snapshots, claims or origins after capture. No new helper/type/module or product API is required. The existing substantive body has eight actual call expressions, all currently using the package-part label through its two-operand signature. The proposed third operand is not implemented. Six existing callers preserve that label and the two healthy publisher callers would supply body, so no new forwarding helper is needed.

Exactly eight existing call expressions must migrate. At43271 pass the previous captured.doc_part_name. At43416 and43510 pass the previous document.doc_part_name. At43595 preserve its exact role expression and pass document.doc_part_name. At43744 pass document.doc_part_name. At44011 preserve role and pass document.doc_part_name. These six migrations preserve their actual initial label byte exactly, so none of their earlier outcomes is relabelled current evidence. All existing package/model custody and work assertions remain intact.

Only Body15's two actual publisher captures at43836 and43837 pass literal body, consistent with the real production compare_body location and normalized_package main location. They retain original role0 and edited role1 and the exact original/edited documents. Construction must assert the actual body story is already present in occurrence/origin/publication association if a directed precondition is needed. Such an assertion checks the actual helper operand handoff, not a posthoc repair or an output-derived expected value.

Actual affected functions are the first cached-control ownership function, damaged-proof function, local-domain function, healthy policy roles/conflicts function and older cached-child-coverage control. Only healthy policy's capture label changes semantically. The other four functions receive operand-only API migration with exact same capture context and require source applicability proof. A later combined product coverage repair would independently enlarge its affected runtime scope. The original thirteen function passes cannot stand in for Body15's new capture and later previously unvisited role/cell/conflict tails. Requalify those actual tails after genuine independent source review. No expectation or wrong-story rejection is weakened. Existing foreign-story damaged proof at43645 must still refuse.

The helper adds one borrowed operand and no additional allocation beyond its already existing one story String ownership. The same two Body15 strings now own literal body rather than the part-name bytes. Actual ordinary capture/work machinery remains the same, and the independently measured resource contract is not requalified by this note. No added parser/read/getter/Source, claim lookup fallback, quota or product story-key change.


The earlier physical fields-nonempty option is superseded by the complete selected mechanism below.


# F387 enclosing physical-node mechanism clarification

Prospective design only, no implemented callable or source repair. This new supplement preserves the original causal MF9c2f3388 and capture-context supplement MF2c3535db byte exactly. Current comparison5e382/progress7d09/canonicald194 and actual100MF eb84a729 remain the frozen source/evidence. Root must adopt a complete mechanism into the sole plan after genuine assessment before a product lease.

## Comparing the bounded predicates

Current semantic active at comparison.rs15711 is the top Field cached phase. Preserve that exact value, evaluation timing and EVERY existing semantic branch. It controls atoms, text/property capture, selected sdt observations and accepted child Field linkage. Physical concordance must not replace it or supply those permissions.

The earlier fields-nonempty proposal is too broad for the intended selected-partition need. It records otherwise irrelevant root instruction nodes before any result/control is selected, allocating paths/local names which no selected result partition needs. There is no reason to incur that extra prefix cost.

The O(1) root-result variant is active OR fields.first().cached_phase. Keep active first, because it already records a nested Field result during an outer instruction phase. This variant correctly adds the actual failing root-result enclosure's nested instruction nodes without newly recording bare root instruction. However, existing child selection at16175-16183 distinguishes instruction and result children. A genuine selected control inside a nested Field result while the root is still in instruction phase can itself contain a deeper complex Field. During that deeper instruction, top active and first cached phase are both false. A maximal partition around the actual selected control can still require the intervening physical nodes. Root-result-only is therefore not proposed as complete coverage for all actual admitted selected partitions. The earlier message recommending it was a bounded option, superseded here for completeness.

## Recommended exact actual-partition scope

Use one local usize open_observed_control_depth in qualify_display, initially0, not a new struct field, vector, collector, helper, trait, registry or Source token. Its invariant is the number of LIVE physical_frames whose existing DIRECT observed_control operand is Some. This is actual same-reader provisional control observation, not an assertion that its later source/model qualification will succeed.

At the current physical-node observation gate15749, use exactly active OR open_observed_control_depth !=0. Short-circuit active first. Evaluate the fallback scalar comparison once only when active is false. This is O(1) per existing element opening and scans neither the Field stack nor the XML ancestor stack. The added scope is ONLY descendants of an already observed real control candidate. A bare root instruction with no selected control remains excluded. The current control opening itself still gets its node from the old active path before its scope is entered.

Increment depth only after an existing NONEMPTY real observed_control frame has been successfully pushed at16526. The existing observed_control Option is already produced at16322-16323 under the original active/Word/sdt admission. Empty controls push no frame and have no descendants, so do not increment. On the existing frame pop16537, decrement only when that popped frame's existing DIRECT control Option is Some, alongside its existing source-end finalization at16539. Do not inherit or repurpose that Option, which would falsely close an outer control when an inner ordinary node ends. Nested actual observed controls each add and remove one. Unobserved nodes never affect depth.

The invariant bounds depth by the number of allocated live frames. The frame element has positive size and successful Vec allocation is bounded below usize capacity, so increment after successful push cannot overflow. Every counted frame is popped at most once, so its matching decrement cannot underflow. EOF or an old reader/semantic error simply drops this local state with the existing temporary observations. Do not add a depth-zero acceptance check, new refusal, sticky state, fallback or changed Result. Existing XML matching, root_done, source/model/constructor checks and all previous old error priorities remain unchanged.

This also closes the deeper instruction-child case that root-phase alone misses, because the REAL selected enclosing control remains an open direct frame while deeper Fields change phases. No ancestor path is compared and no control whose old active predicate is false gains a semantic observation. New records are merely actual structural node openings, produced by the already-running namespace-aware reader and its unchanged physical/projected ordinal counters15737-15748. Unknown subtrees still follow existing read_to_end/protected-residual decisions. No second reader, getter, parser, source copy, Byte-to-Source conversion, allowance or semantic atom is added.

## Exact storage/work and lifetime closure

Create and observe the one local usize descriptor at its actual initialization using the existing cumulative metadata context-storage unit, with checked observer arithmetic and existing invalid-work semantics. It is local metadata state, not a claimed heap/RSS allocation. Existing dispatch_events already counts the actual Start/End events on which the constant-time updates run. Do not fabricate another source/event visit. Count the actual fallback scope predicate evaluation in the existing pending-check unit only if its actual definition remains applicable, otherwise Root must approve a separately named unit and its complete initializer/reset/read census before implementation. No counter or cost may be silently redefined.

At the existing observed_nodes.push15749-15758, preserve actual path, projected path, opening interval, resolved local QName, namespace flag and actual top Field selector. The adjacent current sizeNode+local.len estimate at15761-15769 does not express all real retained capacities. Replace that estimate at this same producer rather than layering a duplicate charge over it. Observe actual node-Vec capacity growth times size_of FieldDisplayNodeObservation, both newly stored path Vec capacities times size_of usize, and stored local Vec capacity bytes. Keep actual cloned path lengths in path-entry units. Capture before-capacity immediately before push and inspect the actual stored entry immediately after push. No clone or producer call may run under the work RefCell borrow. Checked multiplication/addition updates the existing invalid-work flag only, with no new product Result or allowance. All incurred storage remains counted even if later physical/model proof declines.

Close lifetime as well as creation. The only actual node reads are inside qualify_control_sites at15029,15472 and15475. The vector is assigned from the SAME successful reader at16681 and the sole private consumer is called at16689. No external method receives node references. After that consumer returns, discard the proof-only display_nodes Vec with an empty no-allocation replacement, dropping its path/local buffers and descriptor allocation. Do this on both successful and declined attempts, without altering qualified_controls, display/provenance, display_controls, source receipts or canonical facts. A failed earlier reader still drops its local observed_nodes normally. A subsequent actual qualify_display reconstructs both node and control observations before its one private consumer. Do not call the private consumer on stale indices.

This explicit transient lifetime avoids silently adding copies through FieldDisplayNodeObservation's derived Clone14372, GuardField's derived Clone14707 and the actual later shipping GuardField clone10495. The cached proof permission itself remains retained in its existing authenticated metadata/physical Arcs and canonical carriers. Those carriers are not cleared. The old private node indices in display_controls are consumed only by qualify_control_sites during the same reader invocation, so they confer no later pointer or Source authority. All read/call/clone sites above must be rechecked by the genuine applied reviewer. If Root instead retains the old node vector, actual downstream Vec/path/local Clone capacities must be observed at their real copy sites and caller census before qualification, not labelled free or inferred from the first producer. The recommended mechanism is the transient consumption route, not an unreviewed broad Clone rewrite.

## Required real discriminators and unchanged contracts

Preserve the entire original local-domain function and all four existing geometries. True/depth1 and both depth2 cases must gain their genuine source/model correspondence, not a skipped expectation or changed domain. False/depth1 remains healthy. Old tuple, namespace, payload, role/story/part/parser/map and canonical-cell guards stay exact. Every modeled_nodes path is still required, supplied only by a real same-reader event. A missing/opaque/wrong-namespace source node cannot be manufactured by the new scope.

Add only a genuine existing-grammar discriminator for a selected control inside an actual instruction-child Field result containing a deeper complex Field. Prove its real constructor/model/source shape before expecting physical concordance. This distinguishes the complete actual-control scope from root-phase-only. Also include a real root-instruction prefix outside any selected control and prove it does not acquire physical observation or new policy permission. Expected geometry must be literal authored source facts, not learned from a runtime output. No test may manufacture Field graph or Source evidence to make this partner pass.

The story correction is the separately sealed proposed third operand of the existing test helper: eight real call expressions, six preserving their old part-name context and only Body15's two publisher captures using body before genuine capture. No posthoc origin/claim rewrite, dropped story key or changed input package/assertion/role. Its healthy baseline and all previously unvisited role/cell/conflict partners require actual requalification.

New structural node copies and scope checks make resource observations materially affected. Source31's thirteen passes remain historical and their source/semantic applicability must be stated per function, not substituted for an affected current resource run. Retain all original Mixed/public/four-cell/opaque/work inputs and expected assertions. No new allowance, quota or oracle follows from this design. Source32 temporary inverse and inherited Q1577 removal, HLD, strict/FMT, working review, source-resource/scoped/LOCAL and independent lifecycle/final gates remain pending.

END prospective mechanism clarification, no Rust/source/runtime change or writer/Native lease. Earlier dynamic first qualifier gate remains unknown even though the necessary coverage gap is source-proven. Root owns registration, canonical adoption and the separate genuine changed-contract review.


# Exact unit and diagnostic disposition

This resolves the unit alternative in PHYSICAL-NODE-MECHANISM-CLARIFICATION.md for the concrete proposed mechanism. Use existing metadata_pending_checks for the actual fallback open-depth comparison, once only when active is false at an actual element-opening observation gate. Current comparison.rs122 defines this scalar unit and14935-14938 already uses it for a real metadata qualification predicate. Do not invent a new counter, redefine a source-byte/receipt unit or charge a second dispatch. The one local usize descriptor is observed once in existing cumulative context storage at creation. Its push/pop arithmetic operates on actual already counted Start/End dispatches, with the stated live-frame invariant. No exact CPU-instruction, allocator or RSS claim is made.

Retain the specified actual node-Vec/path/local-capacity accounting and failed prefixes. The proposed node-buffer drop changes only transient proof storage after its sole private consumer. It does not change GuardField PartialEq, which excludes display_nodes at comparison.rs14731 onward, or public Result/error strings. The only full normalized Debug emission is the existing optional broad diagnostic at9935-9940. That debug-only diagnostic can reflect transient storage lifetime, but is not a public error-message contract. It remains disabled in all granted captures, and no payload diagnostic is proposed or enabled. The genuine contract review must still assess the exact lifetime/caller proof before adoption. No Rust/source/runtime change. END design clarification.


# Concrete chosen node lifetime and index census

This is part of the single prospective mechanism supplement. Operative choice is WHOLE node-Vec drop immediately after the sole existing qualifier call, not a slice API change, retained-node Clone rewrite or alternative deferred for implementation. The fallback unit is normatively selected in PHYSICAL-NODE-UNIT-DISPOSITION.md. All current carrier signatures and initializers remain, with only one local depth scalar added to the reader. No Rust has been edited.

Current comparison.rs14373 defines FieldDisplayNodeObservation. GuardField owns its Vec at14717 and initializes it empty at14884. qualify_display creates the actual reader-local vector at15672, pushes real observed openings at15751 and moves it into self.display_nodes at16681. The sole private qualify_control_sites call is16689. Actual node reads are15029,15472 and15475. No node reference escapes that call or appears in a returned site. The matched ordinal vector at15158 is closure-local and is dropped with the attempt.

Control-side index census: FieldDisplayControlObservation.node at14384 is a scalar only, copied by its existing Clone14394. Real observations set that index to the already assigned observed-node index at16322-16324. Direct control ordinal in physical_frames is pushed16526 and popped16537, updating that observed control's source end16539. These indices refer to reader-local control observations while the reader is running. They cannot escape as a pointer or Source proof. After the successful read, self.display_controls is assigned16682. Its only product reads are the size predicate14941, iteration15028/node lookup15029, and the reverse insertion loop15502. All execute during the ONE qualifier call, before node disposal. The reverse insertion loop uses atom positions and does not dereference node after disposal. No later product caller reads a control's node index.

Therefore place the empty no-allocation replacement of self.display_nodes immediately AFTER16689 and before leaving that success block. This drops descriptor capacity, both owned path Vecs and each local-name Vec, regardless of whether qualifier attempt was Some or None. Do not clear display_controls, qualified_controls, source/projection data, metadata or canonical carriers. Later diagnostic-only control indices are inert numbers and cannot invoke the private qualifier alone. A subsequent actual qualify_display success first rebuilds both vectors at16681-16682 before invoking16689 again. An earlier failed walk uses its existing local vector drop and never invokes that consumer. No new guard, repeat reader or fallback is added.

The retained site constructor15438 owns its physical path, address, observed-domain clone, pieces and logical-owner vector. FieldMetadataGuardSite11286 contains no node reference/index, and its manual Clone11297 copies owned address/domain/pieces/logical owners/canonical cell. The logical owners retain actual source and physical-part Arcs, exact record and owned domain. Those existing copies and accounting remain unchanged. FieldDisplayNodeObservation's derived Clone14372 and GuardField's derived Clone14707 do not copy discarded node allocations at the later shipping field clone10495. No whole-GuardField Clone rewrite is proposed. This bounds the physical proof buffer to the actual call which consumes it.

The all-call/source-read census must be mechanically checked again in the applied source review. The added local open-control count uses the existing direct frame control Option, never a pointer or inherited replacement. It is updated only after actual nonempty Start push and on its actual End pop, preserving old semantic active and every accepted control/Field transition. Missing or foreign nodes still fail the unchanged node.word/local, mapped original and modeled_nodes checks. The whole-Vec drop cannot turn that failure into permission.

Required additional positive should isolate the existing admitted instruction-child route without inventing display ownership. Use a real outer complex Field with a real instruction-child complex Field. In that child's cached result place a real selected sdt enclosing a deeper complex Field. Use empty cached display text for the outer and instruction-child/deep Field so the outer effective-display segment contract is not assumed to include instruction text. Assert actual constructor nested/cached child cardinalities and empty effective segments from the authored fixture before claiming qualification. This is a prospective genuine factory input, not a runtime-qualified one or fabricated graph. The original text-bearing enclosing/prior-sibling and depth1/depth2 partners remain unchanged and mandatory. A root-phase-only candidate must not supply the selected outer aggregate concordance on this route. Failure of a constructor/display premise must be reported as such, never bypassed by parser or Source injection.

For missing-node refusal, use a real successfully captured/qualified guard and retained source, clear only its prior qualified sites, then invoke the sole private qualifier with its now-disposed physical observations. The actual existing node lookup must decline and the cleared sites remain empty. This is a genuine absence after consumption, not an all-true manufactured Source or successful forged proof. It supplies no extra product read and runs only inside the directed existing test. Keep the thirteen existing damaged-proof partners, including foreign arena/physical owner and missing constructor/parser, unchanged. Their original aggregate custody remains mandatory. No changed expected values or fixture padding may replace those real failures.

New node allocations must be observed at push before any later decline. Removing the old size-plus-length estimate and measuring actual descriptor growth, copied path lengths/capacities and local-name capacity avoids double charging. New scope fallback checks and its one local descriptor have explicit existing units. Dropping the proof buffer is not a negative cost or refund: cumulative observations retain all incurred work, including failed prefixes. No allowance or exact allocator/RSS claim. END concrete design clarification, no source/runtime change.


## INT adoption of Q1717 producer-supported discriminator closure

Genuine independent discriminator contract pass1 reports0 defects,0 smells and0 nitpicks. INT adopts the exact source-backed changed contract below. It expressly supersedes only the mistaken whole-G instruction-child permission positive in the preceding appendix. Source33 and its failed source-premise review remain immutable and unexecuted. This correction creates no new child occurrence, parser, read, Source authority or production handoff. The existing physical-scope mechanism, original four supported positives, strict Source refusal and every pending resource/HLD/scoped/LOCAL/final obligation remain. Actual implementation and runtime qualification are still required.

# Q1717 actual producer and discriminator closure

Prospective changed-contract recommendation only. Root must adopt it into the sole F387 plan after genuine independent assessment before Source34 code. Source33 source2dce/progressa665, its22-member packet, applied1D0S0N report and unsealed Native preparation remain unchanged. No compiler, Native, target query, new observer, parser, source getter or source input has run. This author wrote the Source33 test and is not its independent reviewer.

## Exact distinction on the SAME authored instruction-child input

The whole Source33 fixture at comparison.rs43779-43819 is preserved as immutable historical evidence. Its asserted Root geometry is one instruction child and zero cached children. In the actual selected producer, paragraph capture creates the Root occurrence at20933 and metadata at20965 onward from the already selected ordinary comparison_source_observed(false) receipt. That occurrence calls capture_result_descendants19692. graph_owner20046 visits the instruction graph, but the cached-empty early return20077 prevents the prepared-result capture/bind. instruction_graphs20365 carries only graphs. No instruction-child occurrence or metadata is created. Graph/model coverage is not Source authority.

The actual Root data and the missing child data are different claims. The Root occurrence, its own parser/part projection, physical-part Arc and Root metadata are created by the ordinary Root paragraph producer independently of cached-descendant capture. The public FieldProducerReceipt at text.rs1976 has inputs, frames, controls and completion, but no child Field occurrence list. append_field_source2758 selects the real Root source layout, append_input2671 records the actual control copies inside that selection, and complete_selected3257 checks every non-superseded source-owned control inside that layout. An instruction nesting route does not by itself remove a real control whose original physical interval is inside the Root's complete selected input. Native prepare_producer12422 validates this actual constructor/arena and derives the recorded control original. control_physical_proof13051 independently maps its full and opening intervals through the Root's own captured map. It does not create a child occurrence.

Therefore the SAME authored fixture can supply a ROOT CONSTRUCTOR/PHYSICAL-PROOF POSITIVE from this already captured Root data, subject to explicit genuine receipt/parser/map premises. Use its one real selected control and the existing control_physical_proof on the retained physical part, without another getter or reader. Expected physical start is the sum of the authored document/body/paragraph opening and the authored outer begin/instruction and child begin/instruction/separate Run lengths. Expected full length is the authored selected sdt literal length. Expected source opening is the authored seven-byte w:sdt opening. The original physical paragraph-child ordinal is the literal fifth zero-based child, path[5]. These facts come from fixed authored XML construction, not returned helper geometry or runtime output. Assert actual complete receipt, own parser/map, unique control and full/opening proof before interpreting it. If an ordinary mandatory producer premise fails, report it as such, never build replacement evidence or learn a new expected interval.

That Root proof MUST NOT be labelled successful G concordance or child permission. One actual G call still cannot reach this fixture's selected control. qualify_display first visits its instruction/deep guard recursively, but each absent occurrence returns before a reader at15442-15445. The Root reader then reaches the actual nested begin and finds no child occurrence at16145, setting supported=false and breaking BEFORE that child is pushed or its selected sdt is read. Before that stop the Root is in instruction phase, no control scope is open and no physical-node push qualifies. There are zero eligible node observations by source control flow, not a learned runtime zero. A revised current test must explicitly require absent child occurrence AND metadata, one normal G return, incomplete/unqualified Root and no child permission. It must preserve actual Source-refusal and the Root's genuine metadata/custody. Do not insert a child record, alias the Root record, waive contains_key or infer Source from the Root control proof.

## Explicit correction of the mistaken required positive

This proposal expressly SUPERSEDES cf8's requirement that this instruction-child input succeed as a whole G/child-permission positive. It does not silently erase a failure. Source33's exact presence and later success assertions remain immutable UNQUALIFIED historical evidence, with Q1717 and the independent defect report preserved. The mistake was promoting typed constructor admission to Native source-capture admission. Current Source rules do not promise that promotion.

The replacement contract has three separate obligations: genuine Root constructor/physical proof on the same input, strict one-G missing-child refusal on that input, and a genuine producer-supported structural scope positive on the already captured CACHED-child surface below. No later report may call the instruction child captured, formatting-supported or lifecycle-qualified. If product support for that additional instruction-child Source surface is desired, that remains a separate unimplemented producer extension requiring its own full contract, caller/namespace/work closure and genuine review. It is not smuggled into a test fix.

All original four Root-result enclosing/prior-sibling/depth1/depth2 cases remain mandatory positive G correspondences and unchanged. Together with the source-supported no-control counter partner they discriminate the actual physical scope without relying on an unavailable source capability. The root-phase-only and fields-nonempty implementations are not accepted merely because the instruction-child permission case is now classified correctly.

## Genuine cached-child discriminator and literal units

Use the SAME existing real factory/capture/G route as the original cached-field controls. In an existing test function, author an outer complex Field whose cached result is one complex child Field. The child has one plain visible Run containing X, no rPr, no sdt and no further Field. Root and child have no instruction Fields. Compare two independently constructed packages: ordinary child instruction, then that child instruction with one additional real instrText Run containing the ordinary MERGEFORMAT argument before its separate marker. The outer instruction remains unchanged. This is a new directed control, not padding or modifying an original fixture.

Before measurement, assert literal real constructor cardinalities, Root/child cache X, and actual occurrence/metadata availability for BOTH selected Fields. The existing cached-result capture/bind already supplies this surface, unlike the instruction-child fixture. GuardField::of creates the actual guard and its one result guard. Do all setup, optional Root metadata inspection and GuardField::of BEFORE resetting the existing work observer. Then execute ONE explicit guard.qualify_display(root, snapshots). Its existing recursion performs the child G and Root G as before, not an added reader or second test call. Require actual complete display for both and no qualified control policy, since the authored source has no sdt. Read the existing counter immediately after that call, before other counter-producing operations.

The literal required metadata_selected_events total is12 for EACH package. Recursive child G records visible Run/t and end Run/fldChar,4 openings. Root G records child begin Run/fldChar, visible Run/t, child end Run/fldChar and Root end Run/fldChar,8 openings. Root/child instruction and separate openings have active=false and no open observed control, so they are not recorded. Text and End events are not opening records. There is no rPr projection, opaque subtree, selected control, metadata partition, canonical collector, normalized-package or reconciliation operation inside this window. This fixed12 is authored event census, never a quota learned from a failed count.

The additional instruction Run is still unselected in BOTH ordinary recursive walks and total stays12. A root-phase-only candidate adds the child's instruction/separate four openings in the Root walk and adds its extra Run/two openings only in that walk, giving16/18. A fields-nonempty candidate additionally records each Root instruction/separate prefix, giving24/28. These are prospective source-derived counterfactual units, not executed mutants or current observations. The original enclosed positives independently reject the old semantic-active-only node observer. No new allowance, budget threshold, collector or field is introduced.

## Complete counter producer/callee boundary

COUNTER-PRODUCER-CENSUS.json names ALL ten actual mutating sites in source2dce. publication_parent_at4625, source_child_observed4728 and RunSource::capture18443 are setup-only operations and excluded by the postsetup reset. Reconciliation9225/9502/9724 is not a G callee. guard_source_body_at17351/17415/17466 is the canonical collection path and likewise outside this one-G call. The sole reachable producer here is qualify_display15687's actual node push. Declarations126, TLS225, test reads43773/43775 and Default resets are not additional increment producers.

Inside G, the owners traversal, story wrapper/namespace helpers, FieldDisplayCapture bind_run/nested_field/slot/empty_run/opaque_slot/finish_run, field_display_properties and zero-control qualify_control_sites do not increment this counter. The last returns before selected-control processing because the genuine records contain no sdt. Its other pending/path/context work remains real and is not claimed zero. Existing fallback/depth/capacity observations have their separate units, remain intact and are not substituted for the selected-node count. Every call and producer line must be verified in the genuine changed-contract review before adoption.

## Why no production handoff extension is proposed now

An instruction-child Source extension cannot be justified by the current Root control receipt alone. The required Native child occurrence includes its own role/story/owner/slot, actual bounds/scope, parser coordinates, own part map/physical Arc/hash, prepared association and real metadata. None is supplied by graph_tree. The public receipt has no child Field bounds/scope/projection handoff. The private lower FieldProducerConstructor at text.rs2275 already has some real field ranges/layouts/routes, but those are not an available Native child Source callable or complete namespace/association proof. A new scan of Root XML, another field getter, an inferred control ancestor, Source from bytes or a fabricated association would violate the current no-gain rules.

A future extension could only retain and hand over genuine field/scope facts from the SAME already-running substantive Native constructor, with actual aliases/roles/routes/interval transforms and every initializer/work/failure order covered. Exposing such facts and consuming them would be a material producer/API/authority scope change across lower and upper code. It cannot be called a current permissible comparison-only repair or promised zero-read handoff before that full contract is established. This recommendation adds no such production extension. Source33's reviewed O1 scope, checked costs, whole-buffer drop, story context and all strict Source guards remain unchanged.

## Requested next disposition

Root should adopt this explicit Q1717 changed discriminator contract after different review0, then grant only the bounded existing-test revision. Preserve Source33's failed-premise source as immutable history and its Native prep unexecuted. New current capture/refusal/root-proof and cached-positive premises must fail honestly if unavailable. No expectation is weakened on an actually supported Source surface. All original fixtures, four geometries, work/role/physical/foreign/missing-proof oracles and pending cleanup/HLD/strict/full/scoped/LOCAL/lifecycle/final requirements remain. This is not product GREEN or proof of unperformed runtime. END readonly proposal.


## Adopted Q1725 Q1726 Q1730 test correction

Root adopts the independently reviewed candidate2 disposition on 2026-12-01. Exact scratch material is MF700bdba3, candidate43d8dc8d and prospective appendixf0c3e46b. Different affected contract/candidate pass2 has zero defects, zero smells and zero nitpicks. Candidate1 and its D1 review remain immutable. Preserve the entire earlier d3f53446 prefix and all unrelated contracts, product findings, LOCAL and final obligations.

This bounded correction supersedes the unsupported PAGE/DATE error premise and the earlier Q1335 removal-based source-error fixture with the source-derived sixth ordinary paragraph Run and its separately isolated well-formed control-owner competitor below. Preserve the historical failed oracle and unvisited competitor in their actual beforeimages and execution packets. No old production helper, accepted grammar, instruction rule or Source permission is changed.

Q1725 stays byte exact candidate1: PAGE/DATE helper-only Ok characterization,
source-derived ordinary sixth-Run5of6 error, isolated well-formed control-owner
competitor, combined priority, and unchanged later property/namespace/held tests.
No helper rejection, arbitrary Err or runtime outcome is invented.

Q1726 implements plan715-728 and1069 explicitly in the same existing work body.
A substantive local closure calls actual SourceSnapshots::body in two concrete
modes. G uses the actual source Document/body/bindings, true graph capture and
real part Arc/hash/length. P uses properties_only, no graph capture, empty story
and no part metadata. This work-test wrapper's actual coordinates and parser body
are None. Its G baseline preserves those None operands and does not install a
body-base coordinate merely because a body range is available. That is the exact
selected-call interpretation of plan715's actual-origin requirement, not a new
MODEL root, Source or waived provenance.

Flat and nested inputs perform distinct reset/G/save, reset/P/save and
reset/final-guard/save periods. Complete94-field G/P work vectors are retained and
reported numerically. Baseline source facts and absence of display qualification
are independently asserted. The complete15-field acquisition vector has explicit
labels and compares actual guard to independent G+P fieldwise. Flat G/P literal
facts and the nested real graph remain distinct. No global multiplier, guard-total
calibration, hidden old read, counter redefinition, quota or budget change.

Other native qualification/byte/property/segment/wrapping/scope assertions remain.
All original clone/restore and failed-prefix rollback code is exact. Source38's
new retained-child-candidate diagnostic is preserved by rebasing on Source38,
not the older Source37 beforeimage. Product prefix and other286 functions remain.

The correction remains uncompiled and unrun. The worker must acknowledge this exact current revision before application, preserve its Base and carried changes, and receive a separate bounded source grant. Applied-source assessment and a separate serialized native grant remain mandatory. Actual baseline source facts, isolated old errors, combined priority and all assertions must qualify. Preserve unexpected actual frontiers without learning a new expectation from output. No semantic or provider completion follows from adoption.


## Q1724 operative metadata contract adoption, 2026-12-01

INT adopts the following complete composed metadata contract after genuine independent changed-contract pass2 records zero defects, zero smells and zero nitpicks. The report is `.claude/reviews/F-X387-Q1724-changed-contract-pass-2.md`, SHA256 `8e02b1c73a44682ee50570ef7841b83dbe0d84555b83b4c21bf0be2422d4b4c1`. It closes the Q1745 source-ancestry design defect prospectively. The complete previous702708-byte canonical plan0da0245e remains an exact prefix. The historical worker plan remains unchanged.

The five reviewed materials below are incorporated into this sole plan. Final source-route/public representation is Q1745, then PUBLIC-SIDECAR-WORK-CLOSURE. PUBLISHER supplies successful old metadata selection and atomic expectation transport. UNIFIED supplies independent source/typed channels and finite metadata-only descent. COMPATIBILITY-CALLER-SUMMARY is explanatory closure, with its earlier representation alternatives superseded by the final two representation appendices. This explicit adoption supersedes only their prospective approval stops and unselected earlier placements. It does not turn any pending test or historical source statement into runtime evidence.

Scope is the existing lower `crates/rdocx-oxml/src/properties.rs`, existing Native `crates/rdocx/src/comparison.rs`, their existing test modules, actual affected initializer/caller closure and the existing five declared HLD impact files. No new module, crate, trait, generic parameter, binary, parser/getter/writer read, Source permission or allowance is selected. Existing old public facades retain their signatures. The exact new public observation data shape is selected despite doc-hidden attribution and remains in the final SemVer/API inventory.

Select all eleven new Native real-work fields and the concrete lower metadata/source-route units named in the final appendices. Preserve old94 meanings, equations and actual size-derived totals, with explicit declared containing-type growth and no double counting. Complete new observations must include the new fields and independent G/P baselines, never advertise old94 as the enlarged mechanism's complete work. No TEMP causal diagnostics are restored.

Mandatory strict direct metadata comparisons, independent channel availability, old successful original-biased publication, both-origin-absent/equal-piece/nested transport, real source ancestry, atomic conflicting/missing target handling, old error priority, all directed growing/negative/lifecycle/Q195 controls and old physical/getter/source policy invariants remain. Unsupported constructors or empty observations cannot qualify a promised positive. HLD intent is updated before verification. Full original LOCAL, independent working microscope, scoped and final riders remain due.

The separate retained-input enrollment mechanism3 is NOT adopted by this metadata approval. Q1709's producer custody and strict missing-child proof remain unchanged pending their own clean contract assessment. Source41 and all actual historical execution evidence stay immutable. Root assigns a separate actual source-writer lease only after this adoption is committed and acknowledged.


### Incorporated material, UNIFIED-PROSPECTIVE-APPENDIX.md

# Prospective Q1724 independent metadata carrier appendix

NORMAL consolidated design material, not adopted. This document supersedes no immutable packet or canonical clause. It unifies the selected directions and Root's prose rulings into one reviewable proposal. It is NOT implementation-ready because the public no-origin retention closure in section9 is not established. No Rust candidate, source, plan, progress, HLD or runtime change follows.

Source epoch: frozen Source38 comparison307018fcaf65c13741934e0a821a0c19bbd1527c6a842580f48e5022ef415587, progress d5ad643cc79ec61d1277315eb5682c787aee8ba9e0863da0c4afdb61bb19f46b, source24 MF3a104b2b. Current sole plan0da0245e0b1819d3ba9e906d9cfe78bccd3b662227a4800bf704681af0ae33c7,702708 bytes, retains complete D3f prefix. Q1724 clauses740/742/1063 are unchanged. Upper citations refer to the immutable Source38 AFTER-comparison.rs. Lower source is the corresponding authenticated map epoch, not another worker.

## 1. Required behavior and separate authority

Retain the original tag-only c0/c1 direct negative740. Its text/cache/properties and structural-domain counts are equal but metadata identity differs. Legal aliases/local shadows and redundant declarations with the same modeled semantics remain equal. Preserve every independently changed metadata, opaque context, order and presence negative. Tags/ids/values never identify structural domains or a Source owner.

Source-biased public metadata retention742 remains original-owned under the existing diagnostics, both destinations and independent Q195 baselines. Direct/rejection guards receive no expected-policy rewrite. Neither strict read-only metadata observation nor equality creates a constructor receipt, physical Source, output map, canonical cell, policy owner or budget allowance. Existing Source qualifier checks are unchanged. No missing source proof is manufactured to satisfy the negative.

## 2. Concrete source-node sidecar

Keep protected_source_residual legacy facts and Result exactly unchanged. Extend only the existing observed facade's FieldControlResidualPiece with an owned metadata-node vector for the selected sdtPr/sdtEndPr pieces. Proposed node-event kinds are Enter, Exit and Empty. Each record carries expanded namespace/local element identity, parent identity within that same metadata-piece vector, and ordinal among actual metadata-parent children. Encoded prefix spelling and field-relative Run positions are excluded from semantic identity. The actual form remains recorded, but Empty and an otherwise identical paired known-empty node are semantically normalized where existing modeled semantics normalize them. Existing opaque facts retain every previously protected lexical/form distinction. Absence of the metadata root remains different from present-empty.

Use a metadata-root-relative sequence/tree. A known attribute-free type child must leave a node identity/presence record. Known empty children cannot vanish because they have no attributes. Element order includes modeled and opaque sibling positions, while existing event facts preserve comment/PI/text/reference positions. Opaque subtrees remain existing exact facts and are not newly recursively interpreted. Unknown QName semantics are never invented. Known element names use expanded identity, so alias/declaration plumbing does not become a new difference.

The same existing field_residual_emit_node at properties1663 already owns actual node.name, range/opening_end, selected piece, parent/child traversal and known classification. Append Enter before its actual child traversal and Exit afterward, or one Empty event. Observe only when the optional field-control observation is active. There is no new parser or whole-input pass. Existing modeled attributes remain FieldControlResidualModeledValue835, with the same reached decoder and encoded/decoded data. Bind each modeled attribute to its actual metadata-node record during that emit, not a later XML search or parsed fact string. Keep its old path for existing consumers. All extra node/path/string/vector work is actual measured storage.

At Native field_source_metadata12805, move the new data with the existing control residual at12913. After all old lower reads succeed, construct immutable canonical source boundary records in actual control-record order. Each record owns a comparison-only normalized structural route and four piece-fact vectors. The route ignores ordinary Run/formatting-fragment ordinals but retains actual control/container ancestry and order. Piece paths are relative to their selected metadata root. Keep source/token/physical paths separately as selection evidence, never compare those raw paths as metadata equality domains.

Canonical known values use existing normalization, including decoded tag/alias/binding strings and valid i32 ids. Invalid/unmodeled values retain their actual strict source identity and old errors, without a new validation Result. Preserve all four independent pieces: sdt opening, sdtPr, sdtEndPr, sdtContent opening. Existing opaque facts/context/declarations remain exact under their old rules. The new record does not contain control text or cloned content XML.

## 3. Independent current typed carrier, not physical coverage

The existing FieldControlModelCoverage.controls, runs and run_paths are consumed by physical qualification. They MUST retain their exact old producer population, order, paths and meaning. Q1732 metadata-only observations may not add any item to those lists. A broader model list must not cause previously unqualified source controls to become qualified.

Add a distinct read-only typed-metadata vector and comparison-route bookkeeping to the existing G coverage object. Its concrete record contains normalized structural comparison route, properties presence, alias, tag, id, control type and data-binding values. A separate current-model availability/completion state distinguishes actual complete-empty from unavailable data. The old physical FieldControlModelValue and its selection path are not reinterpreted. The read-only vector contains no Source record or publication capability.

For old graph_control_links visits, append the existing physical record exactly as before, and independently snapshot the current typed metadata. At the same append, retain an explicit physical-model-index to read-only-index association for later EXPECTED comparison-copy updates. This association cannot add a physical record or make a qualifier succeed. New MetadataOnly visits append only read-only records. A missing read-only association may make a required later receipt unconsumable, but must not alter the old physical qualifier result or return an early error.

GuardField gains two independent owned optional comparison observations, source metadata and current typed metadata. They supplement the old instruction/cache/form/flags/legacy/graphs/descendant/display comparisons. No generic observation framework is needed. GuardField::of initializes both unobserved, preserving its existing semantic getter. Actual same-operation G data is installed only from the matching current snapshot records, without another getter or model clone. Whole control observation snapshots, clones and failed-prefix work are counted. Metadata values are never read from a copied normalized string to fabricate a model.

## 4. Q1732 finite metadata-only descent

Root's prose ruling permits finite missing Table/Row/Cell/Paragraph edge visits during the EXISTING graph_control_links phase. It permits no second owner-wide pass, checked Field getter, new parser, new relationship fact or old-error reordering.

The current ordered route is graph_owner19279 -> graph_paragraph19175 -> graph_links19092 -> graph_control_links19114. The final wildcard omits block branches. Accepted run paths do not cover them secretly: content_control1907..1944 excludes Paragraph/Table/Row/Cell/RawXml. Merely threading a borrow cannot supply unvisited current metadata.

Use explicit concrete ExistingGraph and MetadataOnly modes plus the same optional G read-only accumulator. ExistingGraph preserves old graph bodies, checked getters, relationship pushes and Results exactly. MetadataOnly borrows actual held typed members, records metadata and recurses containers, but never calls graph_runs/graph_tree, accepted_run_paths, normalization or relationship lookup. It cannot fill physical coverage. Existing metadata-only raw/table branches do not cross RunContent::Field or Drawing into a different owner scope.

| Existing method | All current callers | Migration |
|---|---|---|
| graph_paragraph19139 | graph_cell19183, graph_control19216/19236, graph_body19252, graph_owner19279 | Add mode. In MetadataOnly skip accepted-run/graph work and call the metadata phase only |
| graph_links19053 | itself19085, graph_control_links19116/19134, graph_paragraph19175 | Add mode and mutable receiver as necessary. MetadataOnly skips the existing hyperlink accepted-path probe |
| graph_control_links19099 | graph_links19092, itself19119 | Record the distinct read-only value. Retain old physical append only for exactly the old paths. Handle finite missing edges |
| graph_cell19179 | graph_table19195, graph_control19221/19224 | Add mode/accumulator and propagate through actual Paragraph/Table/Control children |
| graph_table19192 | graph_cell19185, graph_control19218, graph_body19254 | Add mode/accumulator. Keep row inline iteration, cells, row controls and table controls, no new row helper |
| graph_control19207 | graph_cell19186, graph_table19198/19202, itself19225, graph_body19255 | MetadataOnly delegates to its metadata phase once, not its old graph body. ExistingGraph body stays exact |
| graph_body19244 | graph_runs19001 | Keep drawing/textbox scope independent. Old calls pass None and ExistingGraph to changed callees |
| graph_runs18964 | graph_paragraph19174, graph_control19214, graph_owner19289 | No signature or behavior change. MetadataOnly does not enter it |
| graph_owner19262 / graph_tree19320 | Existing original capture/tree sites | No new call, getter, projection, normalization or memoization change |

The checked current ordered CT_P is already held before graph_owner19279. Tables, rows, cells, controls and properties reached here are actual borrowed members of that owned snapshot. Do not call stored_ordered_result as a substitute current-payload getter, because it may be pending/stale. A nested Field not already reached by the old graph/capture path remains unavailable, never newly opened with a checked getter. It retains its legacy domain unless a real existing path supplies its observation.

The mutable accumulator is local to graph_owner and installed into the snapshot map after the walk. No mutable map borrow spans recursive mutation of snapshots. Keep old coverage.path unchanged. A separate comparison route counts structural containers/control ancestry while ignoring ordinary physical Run fragments. Source and model routes organize equality, not owner selection. Every new held-node visit, route and copy is measured without a new allowance.

## 5. Independent availability rule adopted by Root for prose

For EACH channel independently, compare corresponding complete observations when both exist. A known mismatch in one complete channel is not waived because another channel is unavailable. Absence is neither complete-empty nor automatic inequality. No counterpart fact is fabricated from another input/frame or from text.

An unavailable channel keeps its original legacy semantic/segment boundary for that portion. It does not enable the new fragment-equivalence shortcut to hide an old unequal legacy vector. Keep actual captured facts as owned data without claiming current matched source admission. A legacy equality result under unavailable data is not new metadata qualification, support or receipt permission. Required admitted target contradictions or missing required comparison-copy targets decline only at the existing post-validation correlation seam. There is no new early parser Err or sticky resource/Source channel.

| Actual reachable case | Channel handling |
|---|---|
| Fresh matching G capture with complete lower source and current ordered model | Both observations complete, independent of constructor/part permission |
| Main10339, host16229, selected-related16939 and ordinary-related16967 | Same-call story_document_with_input3801 supplies parser range after successful read. Optional physical map remains separate |
| Direct coordinate-less wrapper16453 | Parser body may be None while actual source/model observations are complete. Strict metadata still applies |
| Ignored Fields | The !ignore_fields gate16304 creates no new GuardField, so no reactivation |
| Actual physical-run fallback19281 | Actual Run coverage is retained. Do not invent an ordered CT_P/control tree or infer that raw source has no control |
| GuardField::of without a subsequent capture attempt | Unobserved metadata, exact old semantic behavior, no new getter |
| Foreign Field with another snapshot432... | No matching live record/coverage. Unavailable, never equal-text-neighbor recovery |
| Missing occurrence, invalid bounds or wrong role faults | Preserve actual captured data and old failed source/display admission. No repair or permission. Compare any OTHER complete corresponding channel, preserve old legacy mismatch |
| Missing current G coverage43335 | Source data remains independent. Current-model metadata is unavailable, not empty or complete |
| Instruction child with no captured Field occurrence, Q1717 | No ancestor Source is borrowed. Any actual current graph data is retained independently, no new child source or permission |
| Old source/graph Result Err | Preserve exact old cause and prefix work, no installed partial new carrier |

The captured-data rule does not claim a private postcapture mutation is a new successful source observation. Existing source guards still classify that corruption, and a required receipt cannot use fallback to pass. No reparse or whole-Field hash is introduced to repair a corrupted snapshot. New supported positives remain required to provide genuine complete observations and cannot be reclassified unavailable to claim success.

## 6. Qualified expected-policy updates

Read-only data does not itself justify a rewrite. The one current producer call is compare_control_from_xml33946, after existing child output, root restoration and leaf shift. Its eight direct caller sites are24505,29159,31920,32315,32840,33256,33311 and34010. They retain their existing old Result/source behavior. Matched prepared-Field contexts may supply the real policy origins. Ordinary controls outside Field guard metadata do not acquire new Field policy.

record_field_control_policy34781 already selects original/edited control records from the current frame. At34814 it has the actual two CT_Sdt models. Extend the existing FieldControlPolicySource with the necessary immutable normalized original/edited read-only metadata, selected by the actual source.site and model, without a new getter. The34839 equal-old-pieces shortcut must also compare the new source-node/model facts. Otherwise an order-only or attribute-free metadata change can publish original while earning no receipt.

For a genuinely qualified target, preserve every old role/story/owner/domain/parser/part/proof/payload/canonical/duplicate check. The current physical model match may retain its actual read-only model index/owner route as a comparison-copy handle, never a new Source fact. Source records keep the actual site.record index. A tag/value/route alone never chooses an expected target. Missing read-only handles do not create physical sites.

At9236..9294, validate edited source/current-model observations against the receipt. Stage only matched expected metadata replacement using original observations. Preserve target structural route and record position. Stage the source/current-model channels together with the existing Control atom and field-control cell. All root/cached representations and the one canonical metadata cell must agree. Repeated receipts, overlaps, conflicting replacements or missing targets retain the owning correlation Error. Duplicate representation of the same verified logical site is not a second receipt.

Extend the existing staged plan and validated installation9323..9398. No part of expected changes before all planning succeeds. Failure preserves the entire expected display/source/model/metadata copy. Direct/rejection guards are never rewritten. Existing ordinary old errors remain earlier than the new required correlation disposition.

## 7. Once work and lifecycle

The lower old reader/attribute/decode Result completes in its current order. Added events come from the existing emit after those reads, not another parser. Each actual source boundary is canonicalized once per actual record, not per scalar fragment. Each current typed metadata node is visited once per actual metadata phase. Permission-bearing control_payload/checks keep their current order/multiplicity unless a separately reviewed exact reuse removes only duplicate new bookkeeping, never an old check. New payloadization does not precede a reached old Err.

Count node/event visits, expanded names, relative-route entries, modeled values, Vec capacities, String capacities, read-only source/model copies, record/receipt interning, clone alias transport, model-index associations, expected staging and all failed-prefix allocations at real sites. Old physical coverage moved_storage and clone census must include new distinct retained storage without relabeling old physical controls. Zero Source/account allowance is gained and no demand refunded. No constant invoice, fake counter, per-fragment metadata parse or allocator-calibrated expected capacity.

Owned facts follow actual snapshot/alias/clone lifetimes. Prepared-to-original handback carries the new read-only vector only through the same actual alias correspondence already used for its owning data. Do not retarget by text, equal models or another field's ordinal. Existing normal/error reverse-restore and transaction suffix rollback remain exact. No borrowed model/frame/account or stale display_nodes index escapes. The old physical node Vec remains dropped immediately after its sole qualifier.

## 8. Required discriminators

Retain exact c0/c1 direct negative and full740 metadata family. Prove known attribute-free node identity, ordered known empty children, absent/present-empty/nonempty metadata, both retained openings, current typed change under unchanged raw source and raw source change under unchanged typed model. Preserve alias/local-shadow/redundant-declaration positives and opaque QName negatives. Do not globally canonicalize unknown material.

Prove nested controls and table/row/cell metadata-only edges with unchanged physical controls/runs/run_paths and unchanged checked-getter/relationship/error counts. Metadata-only records must not make a formerly missing physical site appear. Prove actual unavailable/foreign/missing-coverage/wrong-role/bounds cases and retain all old legacy discriminators. Required admitted target removal/corruption refuses atomically.

Keep plan764 fan-in/fan-out, Unicode scalar versus UTF8 cuts, Text/CData/entity provenance, empty Run/property and special-tab classification intact. Metadata observation cannot consume Run property selections or cross another owner's boundary. Public metadata retention needs both destinations, pending/reopened output, independent Q195 second comparison, ignored-option partners and every original support/lifecycle test. Sensitivities remove only one new channel or consumer at a time, require named failures, then exact source restoration under separate grants.

## 9. Remaining public compatibility fact, blocker before approval

The mechanism above does NOT yet establish all legacy/unqualified public retention paths. record_field_control_policy returns no receipt when BOTH source entries are absent at34794. Its retained/equal-output parents may also bypass compare_control_from_xml. Independent metadata comparison can expose a real difference even though no physical site is available. The availability rule cannot waive that complete known mismatch. Nor may the implementation force a qualified site or borrow whole-field encoding/conversion authority merely to make acceptance pass.

For ordinary non-Field controls this new Field carrier does not apply, which is a source-backed safe case. For a real matched Field-result publisher with both genuine origins and target proof, section6 supplies the existing authority. Exactly one missing origin retains the existing pending/correlation disposition. The unresolved case is a formerly successful Field-bearing legacy/unqualified publication retaining original metadata, with newly complete read-only facts but neither policy origin. No source evidence in this packet proves that case unreachable or identifies its existing sufficient correspondence authority.

Before canonical adoption, enumerate the exact early-retain/None-origin Field publishers and show one of: their old Result already refuses before the new channel matters, their read-only comparison is genuinely unavailable under the adopted rule, or their actual successful old publication supplies a separately specified source-backed retention correspondence sufficient to rewrite ONLY the expected read-only metadata. The third option would need an explicit bounded policy contract and full caller proof. It must not grant tracked formatting, a constructor Source or a canonical control cell. No new such policy is selected here, because its actual operand closure has not been established.

Global Field equality intentionally permits Some/None cross-form projection at text13311..13322. This cannot be silently changed to Some/None metadata inequality. The no-origin return34794 cannot be silently replaced by fabricated data or a blanket postcondition exemption. Preserve public742 and the old outside-domain behavior. A proposed complete contract must close this concrete remaining path before implementation authority.

## 10. Status

Root has adopted Q1732 and the independent availability interpretation for PROSE only. All original A1-A12/consumer/LOCAL/HLD/final debts remain. The full mechanism remains prospective, with the section9 public compatibility fact explicitly open. It is not ready for source implementation or for a clean complete-contract claim. Root can assess this whole material, then assign the bounded publisher/authority trace needed to close that fact before genuinely different full changed-contract review and sole-plan adoption.


### Incorporated material, PUBLISHER-COMPATIBILITY-PROSPECTIVE-APPENDIX.md

# Q1724 prospective publisher compatibility amendment

NORMAL design continuation, not independent review or self-approval. Prospective amendment to the existing unified metadata direction, not a second plan or tracker. Canonical F387 contract0da0245e retains its strict direct metadata duty at740 and original-biased public publication duty at742. UNIFIED-MANIFEST13a1ec26 and LEGACY-RETENTION-MANIFEST2127641e remain immutable. Source citations below use frozen Source41 AFTER-comparison.rs, SHA43d8 identified by its actual source packet. No source, Rust fixture, parser, runtime or implementation permission is supplied.

## Source conclusion and limit

An old successful local tracked publisher is not logically conditioned on a PendingControls receipt. record_field_control_policy34794 returns without pending when both per-control origins are absent, and its34841 equal-piece path also appends no receipt. tracked_field_result starts its inner pending state false37029, accepts its actual compare_paragraph Result37032, transfers the actual policies and pending state, then returns the actual result substring37078. There is no later receipt-required check inside that function. The Source/decoder/model/correlation Results retain their real prerequisites. Thus missing per-control origins do not prove local publication impossible.

For the existing tag-bearing control geometry, control_property_signature39304 excludes diagnostic metadata, control_metadata_diagnostics39314 explicitly accepts differing tags with original-retained diagnostics, and all content-writing branches of compare_control_from_xml preserve original_xml's metadata while replacing only sdtContent. The Run branch33460 returns that replacement to the outer success closure. The common success tail restores the actual original root33941, performs the existing fallible leaf shift, then records policy33946. This is an executing old writer selection with meaningful metadata retention authority, even when physical Source permission is unavailable.

The actual nested diagnostics fixture43636 uses this publisher and expects two original-retained tag diagnostics. It does not assert both per-control origins absent, so it must not be called a qualified both-None public baseline. No new runtime success of that branch is claimed. A real missing-origin success discriminator remains required. This uncertainty does not justify designing the new strict comparator to reject an existing local successful writer branch automatically.

## Selected metadata-only observation

Use the already proposed independent source/model node observation carrier. Do not add entries to FieldControlModelCoverage.controls, checked Run coverage, qualified_controls, producer controls, physical indexes or Source policy owners. The metadata-only correspondence attaches during existing capture to each actual publisher control pointer and its normalized Field-relative node position. Its values are the complete actual captured SOURCE node events and complete CURRENT TYPED node events, independently available. Transparent run splitting does not rename the normalized control/node order. The observation retains exact source capture record/node identity and the actual typed owner/node identity. It is not derived from tag equality, diagnostics, physical bounds, a default tuple or part permission.

At a control publisher, retrieve the original and edited read-only observations from that existing source frame using the two actual CT_Sdt references. The new metadata-only map provides the exact captured node handle and domain, independently of field_policy_controls. If no new observation is available, do not manufacture one from location text or the model pointer alone. SourceSnapshots.controls/roots contain the actual source operands but are not by themselves complete normalized metadata observations. The planned existing source/model capture must retain the corresponding node observation while it already visits those nodes. No new scan of original_xml, control_xml call, reader or getter is added here.

FieldSourceMetadata::control_payload12430 already demonstrates the necessary distinction: it can compare a captured node's modeled attributes and presence with FieldControlModelValue, without a producer permission check inside that function. The new read-only correspondence must identify its actual captured node independently. Reuse the captured residual/typed values semantically, including attribute-free nodes and order from the proposed node event stream. Do not reuse the qualified index to select a node, and do not call a permission-producing helper just to obtain metadata. A typed value alone cannot certify the actual restored raw root, because current typed properties can contradict old source XML.

## Actual producer and private callable closure

Keep compare_control and compare_control_from_xml public/private call shapes and their Result<String> outputs unchanged. There are three calls of compare_control at24507/29740/34012, and eight calls of compare_control_from_xml at24505/29159/31920/32315/32840/33256/33311/34010. They all enter the same existing substantive publisher. No new publication path is added.

The publisher has a local optional metadata-only selection record, not another output String. It retains the paired read-only node observations and the fact that the actual old operation selected original metadata for this exact output. That fact becomes eligible only after the old sdtContent replacement, actual root restoration and leaf-offset shift have succeeded. The old tag/type/binding diagnostics and child Results run first. It is cleared on any old Err. The selected values are original captured source metadata and the corresponding original current typed metadata, each independently observed. The edited observation supplies the exact expected destination target and its pre-policy values, not permission.

To observe root selection accurately, extend existing restore_owner_root21285 with one optional metadata-selection output operand. Its existing five callers remain the same: paragraph26673, table31934, row32335 and cell33287 pass no metadata observation, while control33941 supplies its local optional selection. This observes the existing root count scan and restore_extracted_root call, not a second reader. Its no-root and multiple-root paths keep their existing outputs. They do not claim root restoration. A control metadata selection may still attest sdtPr retained by the actual original_xml content replacement, but root metadata can be attested only from the actual chosen root operand. If roots differ or correspondence is incomplete, retain separate unavailability for that subchannel rather than claim that all original metadata was restored.

The existing record_field_control_policy has one call33946. Add its local optional metadata-only selection operand there and append the metadata-only expectation before its existing permission-only early returns. Preserve its PendingControls attempt exactly: both missing origins still do not grant Source, exactly one missing still sets the same old pending flag, and existing unequal-piece receipts keep their original proof checks. An equal old control_payload piece comparison cannot suppress the new node observation or its expectation. Full node metadata equality may produce a no-change expectation, but its actual publication selection and destination correspondence still remain explicit.

The prospective metadata-only expectation contains: actual original and edited node observation handles, normalized metadata target identity, independently available selected source and typed node events, edited pre-policy events for complete channels, and the actual retained-root/properties selection status. It contains no FieldProducerReceipt, Source, output quota, qualified-control index or fabricated physical coordinate. Its scope is this publisher's selected metadata subtree only. Child text, opaque content, control type/data-binding compatibility, graph, Field identity and other nodes stay guarded by their existing channels.

## Transport and atomicity

Add a distinct metadata-only expectation vector and its finite conflict index to existing Metadata869. Extend field_policy_mark21038 and rollback_field_policy21046 with that vector/index frontier. All fourteen existing mark callers and sixteen rollback callers then cover both families without changing their control flow or source-policy semantics. Keep the old owners/policies/pending fields separate. The metadata-only conflict state must have its own saved frontier and must never mutate a permission state as a side effect.

Every actual Metadata initializer receives empty independent metadata-only storage. There are31 literals in this Source41 epoch at1404/1547/37010/43098/43581/44538/46435/48372/48463/48824/49121/49531/49847/50052/50321/50679/54360/54639/57111/58011/59920/60797/61719/63160/63403/63632/65319/67570/75906/76695/76890. Recount this exact closure before implementation if source epochs change.

tracked_field_result transfers these observations along with the already successful inner comparison. It must move them through the same prepared/original Field alias correspondence used by the planned metadata-only observation carrier. Do not substitute the physical policy index or copy an enclosing owner key. Duplicate identical observations of the same real retained node may share the same target only under that carrier's exact same-observation identity rule. Conflicting selected values, different original nodes or incompatible target correspondence are staged as an unresolvable metadata expectation, without changing an earlier old Result. No partial expected update is committed.

The actual original_xml operand must retain the read-only node association of its existing source capture/child-copy lineage. All eight source-taking callers must preserve that association when they select or namespace-close the corresponding control span. Looking up a typed pointer after an unrelated source selection is insufficient. The new carrier records this association in the existing frame while those old producers run. It does not establish correspondence by comparing XML bytes or parsing the publisher input again. A stale or contradictory source/model association remains an unavailable or conflicting observation under the independent-channel rules, never a successful retained-node claim.

The outer paragraph/control/table/cell/Field rollback marks already enclose nested publication. Extending those marks makes later old Err remove nested metadata selections together with their pending/conflict state. Source storage costs incurred before rollback remain counted. No expectation escapes a failed local publisher or failed tracked_field_result. A successful caller which later drops its private candidate does not publish metadata expectations into another operation.

## Expected comparison without new authority

At the existing postcondition reconciliation seam1935, plan metadata-only expected changes alongside the old source policy stages, then validate all targets before atomically installing either family. Preserve any old pending/error before otherwise-successful new acceptance. The current policies.is_empty early return at8928 must test that BOTH old Source policies and new metadata-only expectations are empty. Metadata-only reconciliation uses the independent node observations already attached to GuardField by the same existing G construction. Its target index must not be filtered by qualified_controls, a physical Source index or producer completeness. No new guard acquisition or second whole-owner walk is introduced. Never add an eager publication Err because the optional new observation cannot be constructed. Each expectation must match the actual edited expected node and its complete pre-policy value before replacing only that node's expected metadata with the original value selected by the writer. The original strict guard remains unchanged when no successful publisher observation is supplied.

Compare each corresponding complete independent channel. Unavailable is neither empty nor automatic inequality. One channel's unavailability does not waive another complete channel's known contradiction. A metadata-only observation cannot promote incomplete input to Source, clear pending physical correlation or validate a control type/dataBinding change. An expectation with an admitted complete target whose identity or pre-policy facts contradict the actual captured node declines at the existing correlation seam. No blanket fallback removes a known mismatch. Source, typed and legacy opaque facts retain their separate duties under the existing availability ruling.

Both-None PendingControls paths can therefore preserve the actual old writer's metadata policy through this new independent observation. They still cannot earn a physical receipt. Equal-piece and nested publisher paths transport the same metadata-only expectation. Direct c0/c1 guards without a publisher remain unequal. A changed payload, lost metadata node, wrong control position, unexpected order change or a duplicated node in actual accepted output remains a mismatch against the exact selected metadata expectation. The expectation cannot normalize all controls to the original package or ignore their contents.

## Resource and discriminator obligations

Borrow existing observation handles where lifetimes permit. Actual retention across inner Metadata uses counted Arc moves/clones or owned descriptor storage, not a whole CT_Sdt/Field clone or copied XML. Charge node/key/event/path visits, source/model payload retention, actual vector/hash capacities, conflict checks, staged updates and failed-prefix storage at incurrence. Finite scalar/root-selection status is observed from already executing branches. No extra input/namespace/root budget, scan or callback follows from this policy.

Required new controls remain in the existing selected metadata test carriers. Retain original c0/c1 direct inequality and all740 node/presence/order/namespace cases. Add source-backed public tag retention with both actual permission origins absent, independent read-only source/model observations present, and no physical receipt before or after. Assert actual compare success, exact original retained metadata, changed payload handling, selected/all accept/reject and save/reopen/Q195 baselines. Runtime qualification is pending and its prerequisites must be asserted before the claim.

Also cover both origins present, exactly one absent with its unchanged old correlation refusal, equal old pieces but distinct newly observed metadata node facts, nested publishers and alias rebinding, source/current typed contradiction, absent source versus complete typed and its inverse, old restore/leaf-shift failure with rollback, later child error after an earlier metadata selection, duplicate/conflicting/equal-text-neighbor targets and no partial expected changes. Faults must not add a synthetic Source, inject a qualified index or change constructor support. Healthy metadata-only transport cannot erase a changed payload or suppress its existing semantic/opaque guard.

This closes the proposed publisher compatibility composition at source and callable level, subject to Root's adoption and different changed-contract assessment. The independent observation carrier still must be implemented and qualified under its full existing node/caller/work contract. No current runtime public both-None success, whole carrier approval, full LOCAL or implementation readiness is asserted here.


### Incorporated material, COMPATIBILITY-CALLER-SUMMARY.md

# Q1724 whole proposal compatibility and caller summary

NORMAL preparation for a different whole changed-contract reviewer. This summarizes UNIFIED-PROSPECTIVE-APPENDIX and PUBLISHER-COMPATIBILITY-PROSPECTIVE-APPENDIX only. Neither is approved by this summary. The two appendices and all earlier manifests remain immutable. No code, sole-plan edit or execution follows.

## Compatibility contract

The current canonical0da0245e promises BOTH strict direct metadata identity at740/1063 and original-biased public metadata retention at742. The proposal changes the mechanism so both remain true. A direct c0/c1 pair without successful publisher evidence stays unequal. An actual successful paired control publisher may alter ONLY its matched expected metadata to the original metadata it actually selected, independently of physical Source permission. Type/dataBinding incompatibility and every actually reached old Result retain their original priority. Source or current typed metadata cannot disappear merely because physical qualification fails.

| Data | Observed from | Meaning and target |
|---|---|---|
| SOURCE metadata | Existing lower field_residual_emit_node and actual Field residual/capture stream | Metadata-root-relative node identity/order/presence and existing attributes/facts. Four pieces remain sdt opening, sdtPr, sdtEndPr and sdtContent opening. No control text or whole-content clone |
| CURRENT TYPED metadata | Actual held current ordered model during existing G graph phase | Separate normalized structural control/container route and properties presence/tag/alias/id/type/binding. Not reconstructed from raw source |
| Physical controls/runs/run paths | Their unchanged existing producers | Permission-bearing coverage and physical qualification retain exact old population and checks. New metadata-only descent cannot populate them |
| Publisher selection | Existing successful compare_control_from_xml output, root restoration and leaf shift | Actual original source/root and corresponding original typed observation selected into this output. No equality heuristic or diagnostic-as-receipt |
| Expected target | Planned independent captured node correspondence on actual edited expected GuardField | Complete pre-policy source/typed observations must match before replacing only metadata. No physical qualified index is required or fabricated |

Source node events are Enter/Exit/Empty with expanded element identity, metadata-parent identity and sibling ordinal. Known attribute-free nodes remain present. Known empty syntactic variants normalize only where existing modeled semantics already do. Root absence differs from present-empty. Modeled attributes bind to their actual emitted node. Old opaque lexical/context/declaration/comment/PI/text facts remain protected. Normalized metadata comparison routes ignore transparent Run splitting, while retaining container/control ancestry and order. Tag or id values never become domain identifiers.

Each source and typed channel compares independently when corresponding observations are complete. Unavailable is neither empty nor automatic inequality. Its portion retains the old legacy boundary, without waiving another complete channel's known mismatch. Retained facts do not claim matched Source admission. Required admitted target contradiction declines at the existing postcondition correlation seam, not an earlier parser failure.

## Historical mechanism statements prospectively replaced

These replacements become operative only if the whole prospective material is adopted. They do not rewrite any immutable historical evidence or current canonical clause.

| Historical statement or behavior | Prospective disposition |
|---|---|
| Initial direction could reuse a broadened FieldControlModelCoverage.controls list | UNIFIED3 forbids this. New typed records and routes are distinct, including explicit old physical-index to read-only-index association |
| Missing Table/Row/Cell/Paragraph graph edges could remain absent from current metadata | UNIFIED4 applies Q1732 finite MetadataOnly descent during the existing graph phase. No full graph/getter/relationship traversal is added |
| No physical source admission means modeled metadata need not compare | UNIFIED1/3/5 require independent strict read-only source and typed facts. Permission remains unavailable |
| UNIFIED6 uses only FieldControlPolicySource and qualified ControlPayload receipts for expected metadata | PUBLISHER amendment adds a separate metadata-only publication expectation. Old qualified receipt checks stay intact. It is not the sole metadata compatibility route |
| Both origins absent or equal old control pieces can return without any metadata expectation | PUBLISHER requires successful metadata selection to be staged before those permission-only early returns. Equal-piece behavior no longer suppresses metadata-only evidence |
| reconcile_field_expected_policy may return when old policies is empty | New early return requires BOTH families empty. Metadata-only expected targets do not require qualified_controls/physical Source |
| UNIFIED opening, section9 and section10 say no-origin publisher closure is unspecified | PUBLISHER supplies the prospective source/callable/atomicity contract for that branch. Runtime public both-None qualification remains missing. This is no assertion that the new whole mechanism is approved or implemented |

The earlier normal unsupported-oracle recommendation is withdrawn under Q1729. The direct tag-only duty is preserved, not superseded. No field equality, Source availability or public retention contract is relaxed.

## Caller and storage closure

UNIFIED4's finite existing methods gain explicit ExistingGraph/MetadataOnly mode and the optional read-only accumulator as listed there: graph_paragraph, graph_links, graph_control_links, graph_cell, graph_table and graph_control. graph_body passes ExistingGraph/None across independent textbox/drawing scope. graph_runs, graph_owner and graph_tree gain no new checked operation. MetadataOnly borrows actual held containers and properties, never crosses into an unreached Field through a new getter, never calls old graph/relationship helpers and never expands physical coverage. Existing old graph bodies retain their old Results and multiplicity.

On Source41, compare_control_from_xml has eight actual callers24505/29159/31920/32315/32840/33256/33311/34010. compare_control has three24507/29740/34012. Their signatures and Result<String> remain unchanged. Their original_xml child-copy/capture lineage must preserve the actual read-only node association. A typed pointer looked up after unrelated source selection is not correspondence.

restore_owner_root has five callers. Paragraph26673, table31934, row32335 and cell33287 pass no new observation. Control33941 passes its optional metadata-selection output operand. The existing root-count reader and restore_extracted_root operation supply root selection. No-root/multiple-root still return their old output, and do not attest a restored root. Original sdtPr retention from the content replacement and actual root restoration are separate recorded subchannels. The one record_field_control_policy call33946 receives the local optional metadata selection after all old output/restore/leaf-shift Results succeed, then retains unchanged permission behavior.

Metadata gains an independent expectation vector, conflict index and saved conflict/frontier state. Its existing fourteen mark consumers and sixteen rollback consumers cover this storage through the extended field_policy_mark/rollback_field_policy methods. Source41 has31 Metadata literals, fully listed in the PUBLISHER appendix, all initialized empty. tracked_field_result37032 transfers the successful inner observations with actual alias correspondence and moves them to the outer transaction. No observation survives a failed publisher or failed tracked result. Aliases do not retarget by equal text/model or copied enclosing cursor.

GuardField gains owned optional source and typed observations. SourceSnapshots/the existing G coverage object retain the new distinct typed/node data and pointer-to-read-only-observation associations through their actual current snapshot lifetime. The old physical display_nodes Vec still drops after its sole qualifier. Field metadata capture retains canonical source records and modeled-attribute node associations. Actual cloning, alias restoration and expected staging include this new storage. No Field, Body, Source or public renderer persistent storage changes are selected by these appendices.

At reconciliation, plan both policy families completely before installing either. Known duplicate/conflicting/neighbor targets cannot produce partial expected updates. Metadata replacement preserves structural target position and cannot change content, opaque residual of another owner, Field identity/form/instruction, graph or physical control permission. Direct/rejection guards receive no publisher rewrite.

## Public exposure and compatibility disclosure

No existing function signature changes in the public lower protected_source_residual or protected_source_residual_with_field_controls facade. No public Native Document, comparison-option, Field, Source, Body, renderer or Python method signature changes are selected. All changed graph/publisher/root-restore/reconciliation methods are private implementation details in existing files. No new module, source file, trait, generic, allowance or Source capability is selected.

There IS a public Rust observation-struct shape change. properties.rs FieldControlResidualPiece823 is pub, doc(hidden), with public fields. Adding its node vector changes external struct-literal construction and memory/storage shape. Binding FieldControlResidualModeledValue835 to its actual node also changes that public observation struct if represented by the selected explicit association field. Native is a different crate, so any node-event record and event-kind types exposed through the public vector must themselves be usable across that crate boundary. doc(hidden) does not make these private or remove source compatibility impact. The appendices specify their semantics but have not pinned Rust identifier spelling or final field representation.

The public FieldControlResidualWork846 may need new real-work fields or another explicitly disclosed observation representation for the selected node costs. The appendices require all real costs but do not pin those final counter member names. This summary does not silently approve extra public fields or claim an API-compatible no-shape-change. Whole-contract assessment must explicitly accept the observation API shape change and finish this narrow naming/representation disclosure before a source candidate is called exact. Existing facade return meaning and old legacy facts/Results remain unchanged.

## No-new-read and old-Result precedence

Lower events attach to the existing emit after the same reached attribute/decode operations. Source facts move with existing Field residual capture. Typed records borrow existing held current payload during the old graph phase, with Q1732's finite metadata-only missing edges and no checked getter/reader. Publisher expectations borrow/move actual captured node observations and observe the existing copy/root-selection branches. Expected comparison consumes retained data. There is no added parser, XML serializer, normalization, physical qualifier replay, current-payload getter or whole-owner scan.

A missing observation never raises a new eager publication Err. A reached old output/root/leaf/child Err runs first and rolls back the new suffix. New complete known mismatch is not hidden by an unavailable physical Source. Actual new held visits/storage/copies/capacities and failed-prefix costs remain measured at incurrence without quota credit or refund. Body/provenance/work capability is not created by these metadata observations.

Required qualification includes the original strict metadata family, actual no-origin and equal-piece publisher retention, exact selected/all accept/reject/save-reopen/Q195 outcomes, nested/alias transport, incomplete/contradictory independent channels, rollback and atomic conflicts, unchanged physical lists/getter counts/old errors and one-axis sensitivities with restoration. Existing successful local branch source reasoning is not a runtime public success receipt. Full LOCAL/HLD/working/scoped/final debts remain.


### Incorporated material, PUBLIC-SIDECAR-WORK-CLOSURE.md

# Q1724 concrete public sidecar and work contract

NORMAL prospective amendment under Q1740, not implementation or self-approval. The original UNIFIED, PUBLISHER and SUMMARY files/manifests remain immutable. Root selected a separate source sidecar and separate new metadata-only observer counters. Its clarification preserves the original94 meanings, equations and assertions, while permitting honestly measured size changes from declared new storage. It does not require fake identical totals after a real layout change. This appendix pins the selected public representation and proposed counter names for different contract review and canonical adoption before code.

Source epoch: immutable Source41 AFTER-comparison.rs in F-X387-Q1730-source41-oracles-20261201. Lower source is the matching existing rdocx-oxml properties.rs. Existing canonical0da0245e remains unchanged. No module, crate, trait, generic parameter, new budget, Source permission, XML getter, parser or serializer is introduced.

## Final cross-crate public representation

All following names live in the EXISTING rdocx_oxml::properties module, are pub and doc(hidden), and are ordinary concrete observation data. Names below are final prospective spellings. This is prose, not a Rust candidate.

| Type or member | Exact type and semantics |
|---|---|
| FieldControlMetadataNodeKind | Enum variants Enter, Exit, Empty. Derive Clone, Copy, Debug, PartialEq, Eq. It describes the actual emit form, not a new XML grammar |
| FieldControlMetadataNode | Struct, derive Debug, with the six public members in the following six rows |
| kind | FieldControlMetadataNodeKind |
| node | usize. Monotone node ordinal local to this metadata piece, assigned on Enter or Empty. Exit refers to that same node |
| parent | Option<usize>. Enter/Empty parent node ordinal, None only for the metadata root. Exit uses None |
| ordinal | usize. Enter/Empty ordinal among this actual metadata parent's element children. Root and Exit use0. Existing facts independently preserve comment/PI/text event positions |
| name | Option<(Option<String>, String)>. Enter/Empty contains Some((expanded namespace URI or None, local name)). Exit contains None, and makes no duplicate name allocation |
| modeled | bool. Enter/Empty uses the already reached field.known classification. Exit uses false. This does not reclassify unknown subtrees |
| FieldControlMetadataPiece | Struct, derive Debug, with public control:usize, piece:usize, nodes:Vec<FieldControlMetadataNode>, modeled_nodes:Vec<usize> |
| control | Actual ordinal in THIS observation.controls, not an owner key or Source coordinate |
| piece | Exactly1 for sdtPr or2 for sdtEndPr. Openings0/3 keep their existing piece facts/attributes/context. A missing root has no metadata-piece entry and is still distinguished by the unchanged piece.source/presence facts |
| nodes | Actual node events in the existing emit order. Root node ordinal0. Unknown subtree root identity is recorded, but its children are not newly traversed or interpreted |
| modeled_nodes | One node ordinal for each entry in controls[control].pieces[piece].modeled, in exactly that existing vector order. Every binding is recorded during that node's existing modeled-value transfer, not by searching a source path later |
| FieldControlMetadataWork | Separate struct, derive Debug, Default. Its exact seven public members are specified in the next section |
| FieldControlResidualObservation.metadata | NEW public Vec<FieldControlMetadataPiece> |
| FieldControlResidualObservation.metadata_work | NEW public FieldControlMetadataWork |

FieldControlResidualPiece, FieldControlResidualModeledValue and FieldControlResidualWork remain byte-for-byte shape and semantic contracts. In particular, no node member is added to ModeledValue and no node Vec is added to Piece. The separate modeled_nodes association binds the existing decoded value without enlarging the old public piece/control payload layout.

This supersedes only the prospective direct Piece-vector and ModeledValue-member placement in UNIFIED2/SUMMARY. Their node semantics remain. It preserves the old94 control-capacity unit computed with sizeof(FieldControlResidual) at comparison12815. It does not claim that every new private containing type has unchanged size.

The public observation result shape DOES change. Adding metadata and metadata_work breaks downstream explicit FieldControlResidualObservation struct literals and exhaustive destructuring. New public node/piece/work types are cross-crate usable. doc(hidden) is not privacy or a SemVer exemption. A versioned release must treat this Rust source compatibility change explicitly. Existing two-argument protected_source_residual and protected_source_residual_with_field_controls signatures and their Result types remain unchanged. No public authoring/Document/Field/Body/Source/renderer/Python signature changes are selected.

## Exact lower producer and work fields

FieldControlMetadataWork has six usize members followed by invalid:bool:

| Member | Actual unit at incurrence |
|---|---|
| node_events | One for each successful push of Enter, Exit or Empty to metadata piece nodes |
| modeled_bindings | One for each actual modeled_nodes entry written for an already decoded/transferred modeled value |
| name_bytes | Sum of the actual namespace/local UTF-8 byte lengths copied into NEW Enter/Empty name Strings. Moving a String is not another copy |
| vector_capacity_bytes | Actual capacity growth times element sizeof for the NEW outer metadata Vec, each nodes Vec and each modeled_nodes Vec. Count retained spare capacity, not length or allocator overhead |
| string_capacity_bytes | Actual capacities of the NEW namespace/local Strings at creation or actual reallocation. No charge for Exit's None |
| fixed_storage_bytes | Actual logical retained fixed members added to the returned observation: the new Vec header and new metadata_work value, once per returned observation. Element headers are already included in vector capacity bytes and are not counted again |
| invalid | Checked arithmetic or observation-counter accumulation could not represent its actual unit. It disqualifies the work measurement. It does not create a budget, clear metadata mismatch, mutate Source permission or alter an old Result |

Existing lower11 FieldControlResidualWork members retain their exact old producers and meanings. New node pushes do not inflate old read_events, nodes or emit_visits as though another parser/emit traversal ran. Existing modeled decoded strings, legacy/qualified fact strings and old payload/context copies remain their existing units. Only genuinely NEW name/binding/sidecar storage is in metadata_work.

Create the new sidecar during field_residual_partitions1513 and field_residual_emit_node1663, after the existing fallible reader/attribute/decode/legacy Result prefix. Reuse selected/control/piece and the actual node classification. Carry the current new metadata-piece/node parent through that same existing recursion. Enter precedes the existing child traversal, Exit follows it, and Empty is one event. Unknown nodes retain their existing early return after recording only their actual root event boundary. No subtree walk is added beneath an opaque root.

The existing modeled-value append remains in its same position. Record its actual element count and append the corresponding node ordinal into the separate association vector. This is new finite metadata writing with modeled_bindings accounting, not another attribute decode or path search. Existing source/token paths remain selection evidence and are not normalized comparison domains.

All new dynamic lower storage begins only in this infallible post-read observation phase. If an earlier old lower parse/decode fails, no new retained sidecar has been emitted. Fixed logical returned-observation storage is recorded only when an observation is actually returned. This is not a claim about compiler stack allocation or allocator behavior.

## Native ownership and nine additional counters

Keep FieldControlModelCoverage and all its permission-bearing members/layout/population unchanged. Its moved_storage and physical coverage transfer retain their exact old units. Keep the old FieldControlModelValue type unchanged. The new read-only G accumulator is a distinct FieldReadonlyModelMetadata, passed alongside old optional physical coverage through the selected existing graph methods and finite MetadataOnly mode. It is installed in a distinct SourceSnapshots.field_readonly_metadata map keyed by the actual Field pointer. Publisher control-node associations live in a distinct SourceSnapshots.control_readonly_metadata map. Neither map is read by physical qualification.

FieldSourceMetadata owns its canonical source metadata sidecar, moved from the public observation and its exact control/piece associations. GuardField owns independent optional source and typed observations as the existing whole proposal specifies. Metadata owns the distinct successful publication expectation vector/index. These are direct concrete retained data, no wrapper or tuple introduced merely to freeze sizeof. Actual source/model/control-node handles remain separate from constructor receipts.

Extend the EXISTING cfg(test) F387GuardWork with exactly the following nine new members, initialized0/false in its existing TLS literal and Default. This is proposed real-work instrumentation for Root's explicit adoption before code. It is not another TEMP causal probe and is not an allowance:

| Member | Exact unit |
|---|---|
| metadata_readonly_source_events:usize | Lower metadata_work.node_events, transferred once immediately after each successful actual lower observation call |
| metadata_readonly_binding_visits:usize | Lower modeled_bindings plus actual new index-association writes/visits during canonical source/model binding. Each real execution counts once |
| metadata_readonly_model_visits:usize | One per actual held container/control visited in the new metadata phase or actual typed metadata snapshot at the selected publisher. No new checked getter is implied |
| metadata_readonly_policy_visits:usize | Actual new publication, transfer, target-index operation and metadata node/value comparison/staging visits. Count the operations actually reached, including failed planning prefixes, rather than declared receipts or unvisited branches |
| metadata_readonly_path_entries:usize | Actual normalized route/index entries written, copied or compared by the new metadata logic. Increment inside the actual operation, without a counting traversal |
| metadata_readonly_copy_bytes:usize | Lower name_bytes plus actual NEW canonical String/node-value payload bytes materialized or copied in Native. This is copied/materialized UTF-8 input/output bytes, not claimed low-level bytes scanned by Rust string equality |
| metadata_readonly_capacity_bytes:usize | Lower vector/string/fixed bytes plus actual NEW Native vector/map/string backing growth and direct new retained headers. Do not count old-owned storage or a moved allocation as newly allocated |
| metadata_readonly_arc_copies:usize | Each actually executed Arc::clone for the new independent sidecars/expectations. A borrow/move/drop is not an Arc copy |
| metadata_readonly_work_invalid:bool | Checked measurement overflow or lower invalid. Tests may not qualify a complete work claim with it set. It does not alter product permission, equality, old Results or budget state |

Name source_events means emitted observation events, not parsed reader events. Policy visits are semantic metadata operations, not a claim about HashMap internals, CPU instructions or allocator calls. Capacity units are logical retained backing/headers, not RSS. Count failed-prefix copies/storage where they occur and do not refund on rollback. New data validity/completion is independently checked by the carrier contract and must not be conflated with this work measurement flag.

Immediately account metadata_work after EACH successful lower call at Native12718/12767/12774, BEFORE pushing its batch or executing any later old lower read. The old94 aggregation stays in its existing position12809 onward. This is essential: a result batch can already have emitted new metadata before a later shell read returns an old Err. Deferring new work accounting until the existing final batches loop would lose that genuine prefix. Do not run a second lower call, scanner or metadata emitter to recover it. On a lower Err, retain its exact cause. Its new dynamic sidecar phase has not started, so no new emitted prefix is invented.

At graph, clone, alias bind, metadata-only missing edges, root selection, policy transfer, reconciliation and rollback, update the corresponding new units at the actual site. Any helper used to observe these operations must not borrow the TLS across recursion or acquire a nested RefCell borrow. Existing old94 update sites remain separate. Lower work aggregates are not re-added during an Arc clone or alias move.

## Truthful old sizeof changes and non-double-counting

Q1740 clarification does not require identical historical numbers after a real approved layout addition. Existing94 field names, their measured quantities and their independent equations remain. In particular:

* Piece/ModeledValue/physical coverage layouts stay unchanged, so the old control capacity at12815 and physical map-growth entry size at19587 are not enlarged by this sidecar.
* The two new SourceSnapshots map headers enlarge sizeof(SourceSnapshots). The existing classifier_transient_stack_bytes expression13570 must measure the truthful new total. Its sizeof-based test expectations may change only by this declared layout addition, using the actual current type, without subtracting new members, fake historical constants or padding assumptions.
* Any old observer that measures an entire containing current type must continue reporting that actual current type size. A full applied sizeof-use census must identify such sites. Do not add that same whole-object header again to metadata_readonly_capacity_bytes. Count only new heap/backing not covered there, or explicitly disjoint new retained headers outside that old whole-object unit.
* New graph/read-only maps and sidecar heap vectors are absent from old physical moved_storage. Their real storage goes into the new capacity unit. The old coverage quantities are neither broadened to pretend they include new maps nor removed.

The original94 acquisition/work assertions and G/P sum equations remain. Where they derive current sizeof, they observe the declared current layout. The old94 vector is no longer advertised as a total complete measure of this enlarged mechanism. Every complete new work assertion must ALSO check the nine new labeled fields and invalid=false. No double-counted summed total is introduced across overlapping old whole-type and new component units.

## Exact initializer and consumer closure

Public lower initialization:

* One FieldControlResidualObservation initializer at properties.rs1287 gains metadata and metadata_work. Legacy observe=false returns empty metadata and default-zero work. Its old facts/controls/partitions/work remain exact.
* One FieldControlResidualPiece initializer1562 remains unchanged. One FieldControlResidualModeledValue initializer1133 remains unchanged. FieldControlResidualWork's existing Default and eleven fields remain unchanged.
* New metadata records/events are constructed only by the existing post-read emitter. New work has one default initialization per selected observation. No initializer can claim a complete node without its actual emit.
* protected_source_residual_impl has its two unchanged facade callers. field_residual_partitions has its one call1283 and field_residual_emit_node its existing root call1630 and recursive call1738. They receive the concrete new sidecar/work and parent-node state, with no second traversal.
* The observed public facade has three Native calls12718/12767/12774 and four existing lower test calls4097/4253/4317/4328. Signatures stay unchanged. Native moves new data and accounts it immediately. Existing lower tests preserve every old assertion and additionally inspect new metadata/work where selected. Their malformed-input comparison retains the same old Err.

Native initialization/transport:

* The two FieldSourceMetadata literals12799 and43605 gain the explicit new independent source carrier. The synthetic no-capture test initializes unavailable, not successful-empty. GuardField::of14146 initializes both observations unobserved and its existing derive Clone shares/copies only actual retained data with new work observation.
* SourceSnapshots keeps derive Default. Its34 actual literals already use their selected existing/default context. They gain empty independent maps through Default, with no fake complete observation. Definition, impl and functions returning SourceSnapshots are not counted as literals.
* The original94-field F387GuardWork definition72 and its one explicit TLS literal gain the exact nine new members. All existing Default resets initialize them automatically. Audit every old94 initializer/reset/read and all new producers/readers before application.
* UNIFIED's exact graph caller table, its no-new-getter and MetadataOnly scope limits, and PUBLISHER's8+3 control callers/5 root-restore callers/31 Metadata initializers/14 marks/16 rollback consumers retain their complete obligation. New map handling belongs to the same actual alias/clone source and rollback scopes, with no Source promotion or graph memoization change.

Required work tests extend the existing lower observation tests and existing Native work body, not new binaries or a repeated full-bank runner. Capture independent G and independent P baselines for the new nine fields, including nested prepared owners and metadata-only block edges. Combined acquisition equals the separately observed G+P vector on the same fixed literal, not2*G. Publisher/expected work occurs in its actual later phase and is asserted separately, not fabricated into acquisition. Old snapshot/read counts and physical lists remain exact. Old lower parse Err has zero new emitted metadata, while a successful earlier batch followed by a later old shell Err retains that earlier new prefix. Add actual missing/duplicate/conflict, alias, no-decrease, absent/empty root and malformed old Result controls. Runtime remains unqualified.

Root must adopt this exact public shape, Q1740 clarification and nine added counter names/units before a source grant. Different independent whole-contract assessment and canonical adoption still follow. This appendix supplies no approval, compiled API, real counters, LOCAL qualification or execution authority.


### Incorporated material, Q1745-SOURCE-ROUTE-WITNESS.md

# Q1745 same-walk source route witness amendment

NORMAL prospective remediation of changed-contract pass1 D1. The review remains immutable and nonzero. This amendment neither approves the mechanism nor alters the sole plan/source. All earlier appendices/manifests remain immutable. It supersedes only their unspecified source-container route handback and adds the necessary route work units. Other requirements assessed without additional findings remain applicable.

Pins: canonical0da0245e, Source41 comparison43d8dc8d0d2c4b30e33f8f8a42f30511a22b5b6c80cad47c3be9e31ac70e0ef3, matching properties.rs f9d9e1d356a45f24a37b3dfe7c54c5c85896c981fd18563e635ded0eb8cf73c3. Actual finding is .claude/reviews/F-X387-Q1724-changed-contract-pass-1.md D1. No runtime qualification, Rust candidate, new parser/read/getter, Source permission or quota follows.

## Missing operand and selected repair

Old FieldControlResidual.path carries numeric physical child ordinals, not ancestor names/kinds. Metadata-root-relative node events also cannot identify a Paragraph, Run, table or hyperlink outside sdtPr/sdtEndPr. Therefore Native must not normalize those numeric paths using current typed routes or a physical projection. Retain an independent source node forest from the same ALREADY PARSED lower nodes. Names, kind, ancestry and order are actual source facts, not inferred from tag values, text or model equality.

The old reader already owns every ResidualNode.name/range/opening_end/items and its FieldResidualNode.path. Nodes are inserted in source preorder. Synthetic wrapper is node0. The already existing field_residual_partitions first nodes.iter loop1519 visits the whole retained node array. The selected producer appends the new witness there after the old fallible read/decode/legacy prefix. It adds no node walk or reader. It uses an observer-only preorder stack to recover parent indexes from the existing physical path depth, checking actual parent-prefix relations while those paths are available. A record's last physical path component supplies its actual sibling element ordinal. This preserves the same source tree without cloning every ancestry path.

## Exact public source witness

Add the following pub/doc(hidden) types to existing rdocx_oxml::properties. They are concrete observations, not capabilities.

| Name/member | Exact prospective representation |
|---|---|
| FieldControlMetadataSourceKind | Enum: Paragraph, Run, Table, Row, Cell, Control, ControlContent, Hyperlink, SimpleField, Other. Derive Clone, Copy, Debug, PartialEq, Eq |
| FieldControlMetadataSourceNode | Struct, derive Debug, with the following ten public members |
| parent | Option<usize>, index into this observation.source_nodes forest, None for an actual input root. Synthetic wrapper is excluded |
| ordinal | usize, actual element-child ordinal in the original source parent, including ordinary Run fragments. Never a normalized ordinal |
| kind | FieldControlMetadataSourceKind from actual expanded name. Only W_NS p/r/tbl/tr/tc/sdt/sdtContent/hyperlink/fldSimple select named kinds. Foreign same-local nodes are Other |
| namespace | Option<String>, actual expanded namespace URI, including None for unbound/no namespace as classified by the old reader |
| local | String, actual local element name |
| source | std::ops::Range<usize>, actual node interval relative to this lower input, excluding the synthetic wrapper. This is NOT a physical part range |
| opening_end | usize, end of the actual opening event in the same input coordinates |
| empty | bool, actual old Empty-event form, obtained from the retained node opening/range form |
| modeled | bool, the already captured FieldResidualNode.known classification, not a new parse/permission decision |
| metadata | bool, the already captured FieldResidualNode.metadata flag. Metadata children never become outside-container route ancestors merely because they have a container-like name |
| FieldControlMetadataSourceRoute | Struct, derive Debug, public control:usize and node:usize. control is the actual observation.controls ordinal, node is the corresponding source_nodes index. This links the old selected control record to its independent source ancestry |
| FieldControlResidualObservation.source_nodes | NEW public Option<Vec<FieldControlMetadataSourceNode>>. Successful observe=true yields Some of the complete actual forest, including Some(empty) if there are no element nodes. observe=false is None |
| FieldControlResidualObservation.source_routes | NEW public Vec<FieldControlMetadataSourceRoute>, in exact existing controls order, one unique link per old selected control |

All names/members above are pinned. Earlier metadata node/piece/work names remain unchanged. Piece, ModeledValue, physical coverage and existing lower11 work layouts remain unchanged. Observation's already disclosed public struct-literal/exhaustive-destructuring SemVer break includes these two additional fields and public support types. Facade signatures stay exactly two arguments with the same Result types.

At the existing second control-record loop1539, append the control-to-source-node link only when that old loop actually creates its control ordinal. Since every actual source node was recorded in the first loop, its exact index is available from that old node index, with checked synthetic-wrapper exclusion. No typed lookup, token, parser arena or Source qualification is consulted. Witness records inside opaque material do not make new controls: source_routes links ONLY old controls. Unknown subtrees are not newly interpreted by the metadata emitter.

## Native route derivation and root scope

Native derives private FieldReadonlySourceRouteStep values from this source forest. A step contains kind and normalized sibling ordinal. The private FieldReadonlySourceRouteKind variants are Paragraph, Table, Row, Cell, Control, Hyperlink, SimpleField, and Other with its expanded namespace/local identity. The observation's actual Field input frame is the route scope, not a document/part/physical Source identity. Keep that frame's expanded name separately in source-channel comparison so a changed input-root kind is not erased.

The existing Field metadata producers20251 and20999 supply a paragraph-framed selected Field source. The test59446 is the one direct private caller. The framing paragraph root is implicit in the route because its actual identity is retained in the frame observation. A simple Field's actual selected outer fldSimple carrier is implicit in that owner scope, identified by the existing unique direct simple[0] selection12686 and the source witness. Nested SimpleField containers are retained, not treated as the outer frame. Complex Field ownership remains the old Field record/descendant guard scope. This amendment invents no complex marker grammar or new Field boundary parser.

Derive the normalized source tree from actual source records ONLY:

1. Omit metadata=true nodes from outside-container route numbering. Their full metadata events/facts remain in the piece channel.
2. A W_NS Run is transparent to container identity. Promote its relevant children to the same nearest retained source container. Dropping a Run does not permit dropping a Paragraph, table, row, cell, control or hyperlink. A foreign same-local Run is not transparent.
3. ControlContent is a transparent XML carrier under its own control, whose Control step remains. Exclude only the actual selected outer Field carrier and explicit framing root identified above. Do not strip arbitrary same-local ancestors.
4. Retain each actual nonmetadata named semantic container, including empty containers that affect sibling order. Retain an Other ancestor of a linked old control with its expanded identity. Noncontainer leaves keep their old opaque/semantic channels and do not create artificial container positions.
5. Number retained children in source order under their nearest retained parent, across retained kinds, after transparent promotion. Thus fragment count does not change a Control route. Inserting or moving a real container changes that route. A control's normalized route is the retained ancestor chain plus its own Control step.

Use the returned parent/ordinal/name data, not raw ordinal arithmetic guessed from FieldControlResidual.path. Retain the old physical path separately as selection evidence. Model routes are independently derived by the already selected current-model metadata phase with the same declared transparent-versus-container rule. The model is not a source-route repair oracle. A complete source observation remains complete when typed coverage is missing, foreign, contradictory or unavailable.

## Simple-field batch source ordering

field_source_metadata12674 has a one-batch complex path and a real multi-batch simple path. The old fact order is shell-first then result Runs12781. That order MUST NOT become physical route order, and no extra whole-view lower call is allowed to avoid this issue.

Extend the EXISTING batches tuple with a private FieldMetadataSourceBatchOrigin value. Its cases are WholeView, SimpleShell and SimpleRun. WholeView needs no transport. The two simple cases retain the actual selected simple owner span, the existing direct Run spans and the actual namespace-insertion scalar descriptors of the already executed child copies. These are source-view-relative metadata transforms, not physical part maps. Preserve the original ordered Run spans through the existing deletion loop by borrowing them for deletion and then moving them into one shared immutable transport record. Do not clone that complete list per batch. Count its real retention and any Arc clone.

The actual selected Field copy and each actual selected Run copy are insertion-only namespace closure at the already executing source_child_observed12691/12705. After a successful lower return, its witness supplies the actual copied root opening_end/empty. The original span and successful output length supply growth. The root header insertion point is opening_end minus growth minus the actual final header delimiter length,1 or2 according to that returned form. This is an observation of that specific old insertion-only copy, not equal-string proof. No extra element_opening call or reader is allowed. Retain checked arithmetic and the existing producer's insertion-only condition. No transport can be claimed from unrelated output of the same length.

For SimpleShell, invert the exact existing Run deletions and Field-root namespace insertion to place its retained witness nodes in the original view order. The old ordered spans/edits are the actual deletion operands. For SimpleRun, remove only that Run copy's generated namespace insertion, map its copied nodes back through the actual Run span, then through the selected Field copy to the same original view. Its root is grafted at the actual selected fldSimple parent, between the surrounding shell children according to the original source position. Parent indexes inside a batch remain its own actual links. Root/ancestor joins use these actual copy/edit descriptors, not a typed route, final fact string or token/part lookup.

Generated namespace header bytes do not create element nodes. Original element ordering can therefore be recovered without a new XML scan. Rebuild normalized child counters from this stitched source witness after all old lower Results succeed. Keep the old controls/facts/partition order and old ordinal rebasing unchanged. Only the new canonical metadata route lookup uses restored source order. Duplicate physical origins, overlapping contradictory copy selections or missing required parent joins cannot be resolved by a neighbor. Preserve the captured forest and mark that SOURCE comparison scope uncompleted if its own required composition cannot be proven. Other complete channels and old legacy inequalities remain active. No incomplete scope may be advertised as a new supported positive.

A full proof packet must include these exact simple batch transforms even if current simple Run observations contain no linked controls. This contract does not assume an empty result vector or a presently unsupported child in order to omit a producer branch.

## Initializer and callable closure

The one public Observation initializer properties.rs1287 gains source_nodes/source_routes. Its old fields and previously selected metadata/metadata_work remain. The existing first and second field_residual_partitions node loops produce the witness and links. The existing emitter still produces metadata-root events, with no second read. No new initializers are added to Piece or ModeledValue. The previously pinned facade consumers remain three Native calls12718/12767/12774 and four lower tests4097/4253/4317/4328.

At each successful Native lower call, immediately account the new work before another old read can fail, then move its forest/routes with that exact batch origin. After all old lower reads, derive and move the canonical source routes with FieldSourceMetadata's sidecar, rebasing only actual control-record indexes. Do not obtain ancestry through optional projection.current_view, FieldMetadataToken or physical control_original. Those existing permission consumers remain unchanged.

The two actual Native producers20251/20999 and direct test59446 retain the same substantive field_source_metadata signature. They do not supply a typed route to fill this source operand. SourceSnapshots control-node correspondence, successful root metadata selection, both-None/equal-piece paths, aliases and atomic expected staging continue to consume this now concrete independent route under the unchanged full publisher contract. All old mark/rollback/Metadata/caller census obligations remain applicable.

## Exact additional work units

Append two usize fields to the prospective public FieldControlMetadataWork:

* source_route_nodes: one per actual source witness node appended. It does not inflate old read_events/nodes or the metadata-piece node_events unit.
* source_route_steps: actual observer stack push/pop, parent-prefix/index validation and source-route link writes performed by this new producer. Count the operations actually reached, not depth multiplied by a declared total.

Existing new name_bytes and string_capacity_bytes include actual additional witness-name copies/capacities. Existing new vector_capacity_bytes includes actual source_nodes/source_routes and observer-stack capacity growth. fixed_storage_bytes includes the two new public observation members and enlarged metadata_work value exactly once at their real retention point. Do not charge old-owned node/name/path storage again. Old lower11 fields keep their old quantities.

Append two additional Native F387GuardWork fields beyond the previously selected nine:

* metadata_readonly_source_route_nodes: lower source_route_nodes transferred once after each successful observation.
* metadata_readonly_source_route_steps: lower source_route_steps plus actual Native source-batch composition, parent/child/order normalization and route-link/lookup steps. Typed route work remains in its distinct model/path units.

These are prospective real units for Root adoption before code. The original94 fields retain their meanings and truthful sizeof equations under Q1740. The new mechanism has eleven additional Native fields, not nine, and every complete assertion must include them with labeled source-derived expectations. No old TEMP fields or causal probes are restored. Existing new path_entries/copy/capacity/Arc units account actual Native route vectors, expanded Other names, shared transport headers and failed-prefix storage without counting lower work twice.

New lower dynamic witness storage begins only after all old lower reads succeed. A lower old Err therefore has no new emitted witness. Account each successful earlier batch's new witness immediately so a later shell Err retains its actual prefix. Native post-read composition/contradiction work is counted where incurred. No counter is a work allowance or product permission, and measurement overflow does not change old Results or erase known metadata.

## Directed qualification and disposition

Keep c0/c1, all metadata node/attribute/presence/order cases and both-None publisher controls unchanged. Add source-backed directed controls in the existing selected carriers:

* One Run versus several adjacent Runs surrounding the same actual control must produce the same normalized control route. Inspect the different physical witness ordinals independently, so equality cannot come from an empty observation.
* Move the same tagged control under or across an actual Paragraph, table/row/cell, hyperlink or enclosing control, retaining equal metadata/text where the old admitted grammar permits. Actual source ancestor kinds/order must differ. Do not obtain a pass from constructor refusal.
* Alias/declaration variants with the same expanded kinds keep routes equal. A foreign same-local r is never normalized as Word Run. Unknown actual ancestry remains source-owned and opaque facts are not globally canonicalized.
* Complete SOURCE and unavailable TYPED must still reject changed source ancestry/order and allow the transparent-Run partner. Independently remove/foreign only typed coverage without deleting the source forest. Observe SOURCE completion and nonempty witness/link premises before claiming the discriminator.
* Cover simple shell/result-Run stitching with actual physical order different from legacy shell-first batches, no physical projection and independently missing typed coverage. Preserve every old raw fact/error and assert exact control-to-witness mapping and work.
* Missing, duplicate, foreign and conflicting source-node links cannot select an equal neighbor or partially update expected metadata. Keep old missing Source refusal and new metadata-only expectations distinct. Include actual earlier successful batch followed by later old Err and zero new checked reads/parser/qualification replay.

All new inputs and runtime remain UNAUTHORED/UNQUALIFIED until separately granted. This narrow amendment supplies the missing callable source operand and derivation contract for different affected review. It does not close the nonzero review by self-assessment, approve source, alter an oracle or claim LOCAL/HLD/runtime completion.


## Retained-input mechanism operative adoption after Q1747 and Q1748 closure

INT adopts COMPLETE3 with amendment1 and amendment2 as the prospective retained-input implementation contract. Genuine independent full composition pass2 closed Weak timing and retained only the temporary-storage definition finding. A different genuine affected pass3 closes that remaining definition. The review chain is recorded below with exact hashes. Pass3 does not independently reapprove its author's original COMPLETE3. The combined ended assessments cover the selected complete contract and corrections, with no unresolved design finding in that composition.

The entire preceding794431-byte metadata-adopted plan356404 remains an exact prefix. Historical worker679d, Source41 and every prior proposal/review/capture remain immutable. This adoption supersedes only the included prospective approval stops and explicitly corrected timing/work representations. Amendment2 governs observable storage and the final43 usize plus invalid snapshot. Amendment1 governs seven Weak-free preparation sites and four safe finalization expressions. COMPLETE3 governs its unchanged reader, identity, copy, API, error and lifetime contract. The complete final work schema and source-epoch caller inventories are incorporated into this sole tracked plan below.

No source implementation, current callable availability, runtime, new Source permission or account is inferred. The inherited Body-work endpoint must be rebound to the actual F405 provider in the same substantive reader before affected integration. Missing provider/context must never cause another read, fallback root or numeric renewal. F405 is still implementing its complete provider, so this adoption does not unblock a formal dependency or supply LOCAL evidence. Root grants actual source leases separately. The present F387 source lease remains metadata remediation only until explicitly expanded.

Q1749 metadata-publication lineage is a separate unclosed supplement. Input enrollment is not a substitute for independent metadata-channel availability or a physical permission waiver. All original direct guard/public/lifecycle/strict missing-child/geometry/foreign/currentness/Word/Python/scoped/final obligations remain. HLD intent and public API/SemVer inventory updates remain mandatory before verification. No hash baseline is re-recorded.

- `.claude/reviews/F-X387-retained-input-enrollment-contract-pass-1.md`, SHA256 `afda7d36d9849b01226492f8a006b0e5fbe474bbb9b01d8205dcaed252b69624`.

- `.claude/reviews/F-X387-retained-input-enrollment-contract-pass-2.md`, SHA256 `954932e9833889781e5c8f08e92078cc5751e612eb7e9738f7b93ac752343a88`.

- `.claude/reviews/F-X387-retained-input-enrollment-contract-pass-3.md`, SHA256 `ea8db94de61b06d35142d39e3e6bce0d0ec4700e6d886b3fdf9d6f7fc66087f8`.


### Incorporated retained-input material, COMPLETE-MECHANISM3.md

# Proposed canonical appendix, complete retained-INPUT mechanism3

Prospective complete mechanism for genuine independent changed-contract review.
No code or approval. This appendix selects the remaining transport, timing,
cost and account choices and supersedes earlier alternatives/open choices in
this investigation. It preserves the full operative0da contract. Source41
43d8/progress9679 and all actual99 evidence remain immutable. Lower citations
are crates/rdocx-oxml/src, Native citations are crates/rdocx/src.

## 1. Exact meaning and authority

The receipt describes the ACTUAL retained Parsed whole-source INPUT copied by
its original constructor, then the actual old Native whole-Run child copy.
It does not publish the current normalized result. Some normalization may
change the current result while that retained input remains authentic. Current
model/graph/payload checks stay independent. No receipt is inferred from equal
bytes, text, owner ID, length, path, ancestor relation or bounding interval.
No extra reader/getter/serializer, Source root, quota, numeric account, callback,
trait, generic type parameter, module, feature flag or policy bypass is added.
Existing public receipt structs remain constructible, with no invented public
API-unforgeability condition. Native uses only its genuine private producer chain.

## 2. Concrete public and private interfaces

Add the following doc-hidden metadata type/methods in existing lower text.rs.
The observation is caller-owned, Default has no allocation and no authority.
It is not resettable. Its shared state is private. Work is available after Err.

```rust
#[derive(Default)]
pub struct FieldInputReadObservation { /* private state */ }
impl FieldInputReadObservation {
    pub fn work(&self) -> FieldInputReadWork;
    pub fn parser_span(&self, physical: Range<usize>) -> Option<Range<usize>>;
}
impl Field {
    pub fn retained_input_observation(
        &self, read: &FieldInputReadObservation,
    ) -> Option<FieldProducerReceipt>;
}
impl CT_Document {
    pub fn from_xml_with_field_input_observation(
        xml: &[u8], observation: &mut FieldInputReadObservation,
    ) -> Result<Self>;
    pub fn from_xml_with_body_work_and_field_input_observation(
        xml: &[u8], work: &ParseCaptureWork<'_>,
        observation: &mut FieldInputReadObservation,
    ) -> Result<Self>;
}
```

The last endpoint composes the approved F405 provider contract. It is proposed,
not callable in the frozen F387 tree. It must be implemented/rebound with that
provider before affected integration, never replaced by an independent read.
No existing public signature changes. These are additive metadata interfaces
and require API/HLD/SemVer inventory updates despite doc-hidden attribution.

Both observed endpoints and their ordinary existing adapters share the EXISTING
substantive CT_Document::from_xml_admitted_with_properties. Its selected private
shape is `(xml, admitted, origins, property_output, parent, observation) ->
Result<Self>`, with final operands `Option<&ParseCaptureWork<'_>>` and
`Option<&mut FieldInputReadObservation>`. Current four-operand core15428 and
its two callers7805/15425 migrate together. from_xml_admitted15420 and its
callers8840/15413 retain their old admission/ordinary route and supply no
observation. No second admission or parse. Existing property_output/origins
are not replaced by the observer. Initial lower field factories remain Initial,
not fake Observed writer producers.

F405 coordination confirms the selected WordParseContext keeps optional cursor
and required actual account independent. Ordinary initial XML borrows its
actually admitted Body owner and finishes it only after the old successful
reader Result. Contextual Some forwards the exact supplied parent, with no
acquisition/reclassification/finalization there. Cursor None, property output
None, observation None or missing map does not erase Some(parent). Observation
presence never chooses an account. All actual old reader/admission/body-final
errors win unchanged. The new output observer finishes after that old Result.

## 3. Observation state, completion and constant-time identities

FieldInputReadObservation stores a used flag, an optional shared
Arc<Mutex<FieldInputReadState>> and an inline zero work snapshot before admission.
State is allocated only after old admission succeeds. A second use marks the
observation invalid and observes misuse, but still lets the selected old reader
execute and return its old Result. It never clears prior accounting or enrolls
another source. No observer error replaces an old Result.

The private state owns:

- Root read identity and length, actual BOM displacement and ready/invalid flags.
- Completed-constructor HashMap keyed by actual Arc allocation identity, retaining
  the actual Arc<FieldProducerConstructor> as value.
- Pending holder HashMap retaining actual completion-holder Arcs and their
  `(slot, Weak<FieldSource>)` records until that SAME completion.
- Final view HashMap keyed by `(constructor identity, slot, source allocation
  identity)`, retaining the actual Weak and resolved constructor association.
- Input membership/placement index retaining actual input-owner Arcs and the
  same-read coordinate placement established by the real factory callback.
- Numeric work specified below. No XML copy, model forest, Source ledger or
  account is stored in this state.

Every identity lookup checks Arc::ptr_eq or successful Weak upgrade plus
Arc::ptr_eq, not just a numeric key. Retained Arcs/Weaks prevent address reuse.
Expected lookup cost is O(1), never a scan of all constructors for each Field.
Duplicate same identity/same association is an alias visit with no extra entry.
Contradictory slot/view/input association invalidates the observation. A failed
reserve, poison, overflow or missing completion marks metadata invalid, retains
actual work and returns None from proof methods. Old XML/reader Results remain.

A private `FieldInputReadObserver<'a>` groups the shared state with the actual
borrowed root `&'a [u8]` during the SAME read. It is consumed by InitialParagraph
and InitialControl, and by their real nested contexts. It has no Source policy.
At actual producer callbacks use existing document.rs3223 reader_input_origin
on that live root borrow and the actual Reader suffix. This proves same live
input and its0/3 displacement without comparing text. Positions then describe
known input identity. A foreign/derived Reader without a genuine same-read
selection is not enrolled. Borrowed input/pointers do not survive finalization.
The public observation keeps only owned completed metadata afterward.

## 4. Exact cursor, paragraph and producer transport

Add `input_observation: Option<FieldInputReadObserver<'a>>` to the EXISTING
ControlSourceCursor<'a>, WordParagraphReadOutput<'a> and FieldProducerRead<'a>.
No new flag is added to FieldProducerIngress. Defaults remain None.

Cursor initializers document.rs3397 WordFieldInput::cursor and3783
AdmittedWordSource::controls are None. The observed CT_Document core installs
Some only on its actual controls_for(xml) cursor, after admission. Cursor
empty3440, take3747 and bind_capture3670 preserve that same observer even when
old cursor.input becomes None. Source registry/map/initial_delivery fields keep
all old values. bind_capture's three actual callers are content_control2618,
text26559 and placeholder2995. No original-input observer is manufactured at
any of those old mapped/source factories. A fresh independent factory is None.

WordParagraphReadOutput has17 literal/destructure occurrences, mechanically
listed in COMPLETE-CENSUS3.json. The two destructures text26849/26895 and
forwarding initializer26875 explicitly move the new operand. Legacy explicit
initializer26794 uses None. All `..Default` legacy/scoped publishers keep None.
The substantive paragraph core takes an explicit observer if supplied, otherwise
inherits the actual producer observer or actual cursor observer. Multiple
supplied handles must be the same state identity, otherwise invalidate metadata.
This is inheritance of an already present metadata observer, not account or
Source inference. It keeps original Source facts/properties/maps untouched.

FieldProducerRead's14 literal sites also have exact dispositions in that census.
reborrow4565, child_reader4686 and revision_continuation4785 clone the SAME
observer. InitialParagraph26857 obtains it from its actual output/cursor.
InitialControl content_control2550 obtains the actual selected parent observer
before old child-facts filtering can discard an unrelated Source cursor.
Output-normalization contexts text11207/11241/11269 and revision1526/1545/1574/
1615 use None. Existing lower tests40389/42113 use None. No produced-output
reader becomes a new original input merely because a recorder exists.

The nine existing initial factory callers remain document14934/15042,
table3780/3886/4411/5062, comments309, footnotes320 and header_footer276.
Only factories with the actual observed root handle enroll. Ordinary others
remain None. Paragraph uses its same live Reader and original start/end.
For Control, group its existing final preparation operand as
`(Option<&FieldProducerCapturePreparation>, Option<FieldInputReadSelection<'_>>)`.
The four real initial-Control callers document15042 and table3886/4411/5062
supply that selection from their SAME live Reader after the old capture and
namespace-producer Result succeeded. The private selection is the observer
plus that actual logical root span and actual reader displacement. No ninth
argument, new lint allowance or SourceMap grant. The old preparation still
controls namespace-opening geometry exactly as before.

InitialParagraph retains the actual Arc returned by its one old
finish_initial_paragraph26884. InitialControl retains the actual Arc returned
by its one old finish at2578. Pass them with the actual retained completion
holder and read selection into the observation, without calling finish again.
Only genuine complete roots enter the constructor index. Their actual
input-owner Arcs enter the input index with the known same-read placement.
A child context shares its real constructor, not a new root. If the factory
cannot prove its actual input association, it simply contributes no proof.
Old optional parse failure, swallowed error, model and completion order stay.

## 5. Seven raw-view pairing sites and COW timing

Add substantive private `FieldProducerRead::record_input_field(&mut self,
field: &Field)`. It checks actual Parsed source, actual private binding,
completion-holder identity, actual slot and observer identity, then records
Weak<FieldSource>. No new fields in FieldProducerBinding or FieldSource.
It is inactive with observer None. It is not a generic traversal.

Five direct assignments16523/16605/16707/16801/20543 pair AFTER actual Field
construction and binding. Ordered-result binding sites11291/16614/19618 are
not whole-Field sources and never pair that result slice as a whole input.
The complex completion performs a final pairing AFTER source bookkeeping19591,
actual old registry Results and route relocation, before its successful return.
This refreshes only its own original substantive source-construction handoff.
The grouped actual raw replacement pairs AFTER22136 with its real group slot,
not the earlier typed alias. These are the seven selected pairing points.

Group helper field_span_runs22015 retains its eight arguments. Replace only
its final operand by
`Option<(&[Option<Arc<FieldProducerBinding>>], Option<&FieldInputReadObservation>)>`.
The sole production caller21047 supplies actual bindings/observer. Existing
used test61614 retains None. None-versus-Some binding behavior remains exact.
Source copying, source-owner ID and publication/map updates retain old order.
No observation creates a missing binding.

Pending records retain completion-holder identity until actual finish. On
successful completion, resolve that SAME holder once and move its records into
the final constructor/slot/source index. Keep invalidated older Weak records
unqualified, not renewed from bytes. Completion failure retains work and no
proof. An observed raw Arc clone remains eligible. Arc::make_mut disassociates
or COWs into another owner, so stale Weak fails. No equality fallback.

In particular run_field_for_write29132's private detached raw materialization
cannot qualify from its unchanged old binding. It receives no new association
outside the actual reader and correctly returns None. The ordered fallback
raw splice30428 already clears its producer and remains unchanged. New or
unobserved views are not repaired. A new real original reader/source-copy
handoff may establish its own association only through the seven selected
actual sites and valid completed read membership.

Weak handles can affect Arc::make_mut allocation, so no zero-overhead claim.
Count actual handles and retained owner allocation storage, including stale
Weak lifetime and actual final-completion moves. Do not retain strong source
Arcs just to force pointer stability or copy a source merely to create a stamp.
The existing live Field owns its data through the synchronous validation.

## 6. Lower retained-input receipt algorithm

Require a ready successful observation, actual Parsed source, actual binding,
completed holder, constructor identity in the retained index, actual slot and
successful current Weak/Arc match. Reject New, expired/incomplete/foreign read,
wrong view, ambiguous group, unsupported operation-frame-only view or any
metadata-invalid state. Check the real recipe/layout's complete coverage and
all actual input-owner memberships. Source ID or length alone never qualifies.

Reuse the substantive append_field_source2758 metadata semantics with the
actual constructor and actual stored raw length. It emits the genuine original
Input/Generated pieces and actual selected control/opening origins. No XML is
cloned and no serializer/getter is invoked. Complete only an exact finished
frame2962 and successful complete_selected3257. Any pending, unmatched origin,
crossing piece, duplicate opening or incomplete coverage returns None. Final
receipt describes the whole assigned raw view. For a grouped publisher, use
its group slot and full layout. Do not substitute ordered_result.normalized_xml.

All inputs in this actual return are known members of that read by the checks
above. Public coordinate values describe those known identities. Native calls
this exact method with its own enrollment's observation and consumes the return
immediately. No externally supplied map is needed by lower.

## 7. Native one-read enrollment and caller dispositions

In existing comparison.rs select crate-private NativeFieldInputEnrollment with
`read: FieldInputReadObservation`, actual `part: Arc<Vec<u8>>`, existing hash,
a real input-to-part piece Vec and a Mutex holding the last observed work
snapshot. No generic registry or global lifetime. Main and related story
readers/guards are the two actual consumers. The existing SourceSnapshots and
NativeParserCoordinates gain an optional Arc handle, default None. All current
literals and clones are listed in the census. Descendant/result transforms
clone that SAME handle with their actual view transformation, never reanchor
an ancestor or infer a new owner.

story_document_with_input3801 keeps the old wrapper/parse order. Its selected
private return is `(CT_Document, Option<Range<usize>>, FieldInputReadObservation)`.
Use a fresh default out observer in place of its one old CT_Document read.
story_wrapper3899 still writes the exact old prefix, copies inner once3931 and
writes the exact old suffix. Retain that actual copy ordinal/offset, not a
posthoc byte search. Wrapper bytes remain Generated. At the caller combine
that actual copied interval with its already owned physical input recipe.
No map or generated-only input means no enrollment, not a new parse.

All19 direct helper callers in the prior exact census migrate together:
1614/1616 main pair,3316/3317 story pair,3798 model-only wrapper,10339 main
source guard,16229 textbox source,16940/16968/17019/17039 related variants,
40805/40807 textbox comparison, and tests42117/42243/44102/44307/44467/45015.
Model-only3798 still returns .0 and discards metadata when no proof consumer
exists. All24 model-only callers retain their old Result and no automatic
Source inference. All27 wrapper and21 direct document-parser sites retain
actual production/test dispositions from the census. No late reparse to fill
observation. Synthetic input retains only its authentic copied portions.

Native package loader document32128 replaces its one existing ordinary reader
call with the observed sibling. Obtain the actual part Arc from the same
existing lookup by using OpcPackage::get_part_shared1181 or the existing lookup get_part_shared325 once and borrowing those
same bytes for all existing source work. No second package read or hash scan.
Retain enrollment with the same DocumentModel custody. Add an optional Arc
field there. Clone shares it with counted Arc cost. unproved/default have None,
into_inner drops it, PartialEq/Debug remain model-only. opening_pair's one
production caller32434 supplies its actual reader enrollment and tests104809/
104810 supply None. Keep/hinted reuse carries only the exact prior model/read
pair and actual part Arc. Scoped read carries its own actual observed context,
otherwise None. Never reparse kept/scoped data solely to populate this field.
DerefMut retains immutable original-input custody but retires the opening token
as before. Changed part Arc or missing recipe cannot pass the later join.

A direct package read with BOM records the actual0/3 reader displacement using
reader_input_origin, no second scan. parser_span projects the caller's physical
span into THAT logical reader domain and validates bounds. Enrollment's
input-to-part map carries the reverse displacement. Wrappers have their actual
recorded displacement and generated prefix. This is same-reader coordinate
projection, not guessed path rebasing or rewriting constructor slots. Existing
parser arena checks stay exact in the selected logical reader domain and
physical part checks stay separate. No raw source authority is added.

The existing positive/refusal geometry helper sources obtain the actual
loader/helper enrollment. Existing None/parserless test inputs stay None.
No same-byte model or bare parser range manufactures a token. Body capture
parameters retain the actual parser range plus optional genuine enrollment
through their existing grouped input operand. No extra Body source read.

## 8. Actual old-copy composition and strict proof

Preserve the fourth copy result from existing source_child_observed4672 in the
private child_source handoff. Supply only its actual enrolled part recipe.
The old source_fragment Result4764 still executes first. Its successful
copy/insert pieces4771 are metadata, not a second writer or scan. Child-source
parser/result transforms retain their real ordinal, scope and enrollment.

At the control Field branch20984, after old capture/result-source preparation,
call the lower retained-input endpoint with that actual read observation.
Privately join its original-input recipe to the actual whole-Run copy artifact
through the SAME part Arc and authenticated input-to-part map. Reuse existing
FieldPartProjection selected-range/piece logic. Numeric ranges apply known
identity, they do not establish it. Require exact ordered coverage, no overlap,
no unmatched copied source and no ambiguous repeated occurrence. Keep actual
recipe occurrence ordinals when physical ranges repeat. Never deduplicate by
bytes or choose one of several matches. An incomplete join stays None.

The output frame is the ACTUAL whole-Run child view. Generated namespace
insertion pieces are Generated. Map the selected authentic control and opening
fragments through the same joined pieces with exact complete coverage. A
selected-only Field slot cannot authorize unrelated shared-Run bytes. A real
grouped slot can describe its actual whole shared publisher without creating
another physical owner. Unknown/gapped/crossing/group-mismatched/duplicate
claims remain pending under the existing guard. No whole-result recipe is
renamed whole-Run recipe.

Feed the resulting genuine metadata into the EXISTING origin/projection
construction. Keep all canonical domain/cell, role0/1, constructor input0/root,
parser/arena, current map/hash/span, original scope, G/model/physical/payload
checks unchanged. No ancestor waiver, equality-based permission or new read.
Original instruction-nested missing occurrence remains missing and refused.
All old Results run at the same stages, and the observer itself creates no
new Result to replace them. Existing strict missing-proof handling remains.

## 9. Exact observation and reset/read contract

FieldInputReadWork is a concrete public doc-hidden Copy/Default/Debug/Eq numeric
snapshot owned by the observation, usable by Native even when dependency
cfg(test) is absent. Its exact fields are listed in COMPLETE-WORK3.json. Counts
are real producer events. Capacity fields use actual reached Vec/HashMap
capacity growth times entry size, not future invoices or exact malloc claims.
All additions/checks are checked. Overflow marks metadata invalid and is
visible, never grants quota or replaces an old Err.

Default observation is inline zero/unused. begin after admission creates and
counts state, root handle and live-read metadata. Shared handles are cloned
before a state borrow and counted after that clone outside reentrant borrowing.
Constructor/holder/input Arcs and Weak records are charged at actual insertion,
including aliases, failed roots, stale pairs and later reader errors. Resolve
pending pairs once per completion. Count receipt pieces/controls/openings and
actual metadata capacities at construction, not from the final success total.
No XML byte clone is charged because none is added. Any real old COW/allocation
retention from Weak is separately observed as stated above, not called free.

Native observes an out receiver even after an old reader Err, records actual
work and then propagates that unchanged Err. If reader succeeds, keep the
receiver in enrollment. Enrollment's private last-work Mutex starts at zero.
At actual root/receipt handoffs, reconcile monotonically increasing snapshots,
record only the checked delta and update that baseline. Do not repeat the
whole cumulative root bill per Field. Do not call work() while holding its
state mutex or clone an observer inside an observation borrow. Any failure
leaves work-invalid/pending facts, not a reset or a source/account renewal.

F387GuardWork gains one typed `input_read: FieldInputReadWork` aggregate. Its
existing94 fields keep exact meanings. The only explicit F387GuardWork TLS initializer214
adds FieldInputReadWork::default-equivalent zero construction. Existing
Default resets automatically reset the new aggregate. No old reset may clear
a live read's own cumulative work or membership. Native merging is actual
delta accounting only. New tests read the aggregate and complete work snapshot.
Existing15 G/P acquisition assertions and all old quotas stay unchanged.
Complete vector output includes the new typed subrecord, not a false legacy
94-field flattening. Future capture validators must reflect that exact schema.

Native part/enrollment Arc clones and actual copy-map Vec growth use the
existing actual metadata_arc_copies/context_storage/path/piece units where
those meanings apply. Any cross-module observer function performs substantive
checked accounting only, with actual main/related/model-clone consumers, no
new generic forwarding layer. Index/read-specific units remain distinct below.
Do not double-charge the same copy in both the lower snapshot and Native units.
Lower handles and Native enrollment handles are different actual allocations.

## 10. Closed test matrix, scope and acceptance limits

Use existing F387 test modules/functions and carriers, no module/file/binary.
Positive actual old enclosed/sibling depth1/depth2 geometries must qualify exact
child logical owners from real capture. Pair normal Arc clones, actual group
publishers, same actual main and related readers, and real wrapper/BOM mapping.
Preserve all original input literals, cell/domain expectations and work limits.

Negatives: foreign read with equal text/coordinates, wrong part Arc even with
equal hash, wrong completion holder/slot, expired or COW source Weak, unobserved
detached view, incomplete constructor, result-slot versus whole-slot mismatch,
missing instruction child, generated gaps, duplicate or ambiguous occurrence,
wrong story/role/arena and missing original context. Old metadata admission,
writer and callback errors must retain priority. None and metadata failure
cannot mint Source. Inactive observers create no new metadata allocation.

Directed work controls separately prove one root attempt and callback per old
read, constructor index entries/capacity, no per-Field global scan, seven actual
pairing sites and stale-pair failed prefixes, actual receipt costs and delta
merging. Capture reader/getter/writer multiplicity before/after on the SAME
inputs. Test actual optional old failures and otherwise-successful metadata
refusal without changing oracles from runtime. Genuine Some Body parent stays
same through observation, cursorNone and final caller acceptance. Ordinary
None retains independent admitted ownership and old finalizer order.

Product scope is existing lower document/text/content_control/table/revision
files only where this exact transport/grouping is needed, plus actual Native
comparison/document consumers. Existing comments/footnotes/header_footer and
placeholder output initializers remain None or inherited from their actual
producer/cursor, never independent observer factories. They are in the required
caller census and must typecheck, without unrelated implementation. No new
source file. The exact existing five HLD impact files describe current intended
read/part/proof/account/work/API behavior, never completion history. Update
public API/SemVer census for the additive endpoints/types and private unions.
No hash-baseline rerecording.

Source41 actual first-errors/work bodies both PASS under actual99. This is not
proof of this proposed implementation. Previously observed remaining support
failures and enclosed geometry failure remain open with their original inputs.
Full Native/Python/lifecycle/working/scoped/resource/HLD/provider/final gates
remain pending. Obtain genuine independent whole changed-contract review and
Root canonical adoption before product code. Then implement the complete
selected contract, freeze applied source and independently review before any
new serialized Native grant. No self-approval or current runtime credit.

## 11. Exact ordered join and completeness boundary

For each lower Input piece retain its constructor input ordinal and slot, resolve
that actual retained input owner in the read index, and translate its exact
source subrange through that recorded same-read placement. Compose that
physical range with the actual Native copied-view pieces in emission order.
Use FieldPartProjection::capture for each known executing view and
selected_range11001 for complete copied subranges. Split only at actual
existing piece boundaries, preserve occurrence ordinals, and require contiguous
coverage in the target whole-Run view. A Generated piece supplies no physical
claim. Map controls and openings by the same selected-range rule. A range that
crosses a generated hole, a missing placement, repeated ambiguous occurrence,
wrong slot, or a recipe not covering the actual whole view declines. No sorting
by equal text, bounding-box fill or coordinate equality discovers an identity.

The original Field input may occupy only a proper subrange of a grouped Run.
Only a genuine complete group recipe whose actual stored layout covers that
whole Run may authorize the Run frame. An individual slot with surrounding
bytes outside its recipe remains insufficient. This refusal is intentional and
requires a negative pair against a genuine supported group. Existing strict
missing instruction-child permission remains independent of root concordance.

The public work snapshot has31 usize fields and one sticky bool, exactly named
in COMPLETE-WORK3.json. It records nominal retained source storage separately
from actual copies. Weak-induced retention is not described as newly allocated
bytes. At the seven existing substantive Arc::make_mut source sites listed in
the census, Weak-only disassociation with one strong owner moves FieldSource
without a raw Vec clone. Multiple strong owners already take the old clone
path. The new metadata schema counts actual Weak/index/receipt operations and
nominal retention, with no exact allocator or RSS claim. No new traversal or
mutation hook is added to those old source writers.

The endpoint marks readiness only after the old selected reader and original
Body-owner finalizer return Ok. On old Err it marks the out observation not
ready, keeps incurred counters and propagates that exact Err. Pending or invalid
metadata never creates a replacement error. Field proof consumes only a ready
completed root with all actual association checks. A model with changed source
or detached unobserved write remains unqualified without rerunning a reader.


### Incorporated retained-input material, Q1747-Q1748-AMENDMENT1.md

# Q1747 and Q1748 narrow mechanism3 amendment

NORMAL prospective remediation after the genuine retained-input enrollment contract pass1 ended with2 defects. That review and COMPLETE3 remain immutable. This amendment addresses only their Weak-pair timing and receipt-work gaps. It is not self-approval, canonical adoption, Rust candidate or runtime qualification. Root's current metadata-adopted plan is794431B/356404af080f6fd69ef221371f391758379a797d18d2b01158c1c42fc689a91c, preserving the entire old0da prefix. Retained-input enrollment is still unapproved. Q1724's separately adopted metadata mechanism and new11 units are not modified.

Read with Q1747-Q1748-CENSUS1.json and Q1747-Q1748-WORK1.json. Source citations use immutable Source41 and its matching lower text.rs. The seven substantive source handoffs remain the COMPLETE3 handoffs. They now have seven Weak-free preparation expressions and four actual Weak-finalization expressions, because the four simple branches converge at their existing wrapper. Do not describe this as seven unsafe immediate downgrade calls.

## Q1747 actual safe pairing chronology

The COMPLETED original read/constructor/slot/private-source association is still required. The correction does not use a binding alone as proof. Stage a finite candidate at the actual construction point, but create neither Weak<FieldSource> nor a strong source Arc there. Existing exclusive access and old registry/source bookkeeping must complete before source enrollment.

Introduce one substantive private FieldInputPairCandidate with exactly: state:Arc<Mutex<FieldInputReadState>>, holder:Arc<OnceLock<Arc<FieldProducerConstructor>>>, slot:usize, site:u8, source_identity:usize. site has the fixed S1..S7 values in the census. source_identity is the actual Arc::as_ptr scalar of the currently owned FieldSource, never dereferenced and never sufficient proof. The candidate owns no FieldSource, XML, model, borrowed mutable Field or new root. Its lifetime is only that existing function's actual owned Field handoff. It is consumed once or dropped on old failure. No operation history, global queue or reset API is added.

Replace the unimplemented immediate-Weak record_input_field operation with two concrete private operations. FieldInputPairCandidate::stage receives the actual &Field, borrowed actual FieldInputReadObserver, independently supplied expected live constructor completion-holder Arc, and fixed site. It verifies that observer/private binding/holder/slot and returns the candidate. The ordinary producer callers obtain the expected holder from their live FieldProducerRead constructor. The group helper uses its separately forwarded actual expected holder. No forwarding-only method on FieldProducerRead is added. It does not look up by text or source_id. FieldInputPairCandidate::enroll consumes it with the actual final &Field, rechecks the same private binding/holder/slot and actual source allocation, and only then creates the Weak and performs COMPLETE3's pending/completed index association. It never self-enrolls an unregistered constructor merely because holder.get is Some. Factory callbacks still establish same-read completed membership.

A missing observer makes staging inactive with no handle clone or allocation. A staged candidate whose source allocation/binding changed does not follow the replacement by equality. Only another actual selected S6/S7 handoff can attest its own completed old source construction. Candidate Arc clones are counted at actual clone before any later old Result. The scalar identity cannot outlive the actual local owned Field and does not replace final Weak/Arc and constructor/read membership checks.

| Site | Weak-free preparation | Actual enrollment after the old successful handoff |
|---|---|---|
| S1 empty simple binding16523 | Stage only after actual Field construction/binding | Existing parse_simple_field_with_summary_observed wrapper, after parse body Ok(Some) and mapped.register16481, before wrapper returns |
| S2 ordered simple binding16605 | Stage, then retain every old ordered-result binding/cache/summary step | Same wrapper after body and registry Result |
| S3 comment/physical-cache simple binding16707 | Stage, then retain old cache assignment and summary | Same wrapper after body and registry Result |
| S4 final simple binding16801 | Stage, then retain old summary | Same wrapper after body and registry Result |
| S5 complex direct binding20543 | Stage only, without a source Weak or strong Arc | AFTER get_mut20557, normalization budget20566, old registry/publication and annotation/cache/summary work, and the existing valid decision20685. If valid, enroll before parsed is moved into actual instruction child, cached child or completed output20700..20725. If invalid, discard without a Weak |
| S6 final complex derived bookkeeping19591 | After the old source metadata COW and actual derived owner creation | AFTER register_forwarded/register_result19633..19643, route relocation19649 and the existing summary block, before publish_complete_complex_result successfully returns |
| S7 grouped actual raw copy/binding22131/22136 | AFTER the entire make_mut source block22124..22151 ends | AFTER existing registry/publication bookkeeping22154..22177, at the end of this actual per-Field iteration and before the next field/output branch |

S5's staged candidate cannot affect the unconditional Arc::get_mut tuple operand20557: it holds no source Arc or Weak. Do not replace get_mut, skip its publication facts or force COW. S7 never borrows &Field while publication_owned/field_owner_id are still live mutable references. It creates its candidate outside that source borrow and enrolls only after the old registry success. S6 is an original construction handoff, not a repair stamp on arbitrary normalized output. Ordered-result slots11291/16614/19618 remain excluded.

The four simple branches use a single local optional candidate in the EXISTING parse_simple_field_with_summary_observed. Add a seventh output operand &mut Option<FieldInputPairCandidate> to its sole private parse_simple_field_body call. Each actual branch supplies its own S1..S4 candidate. Recursive simple reads have their own existing wrapper/local candidate. The wrapper performs the old mapped.register on the returned immutable Field, then consumes that candidate. Its old registry takes &Field and does not replace raw XML between stage and enroll. No borrowed raw/source value escapes the body. An old body/registry Err drops the candidate and propagates the exact old Err, without a new source entry. No public simple parser signature changes.

For S5, stage locally while the actual FieldProducerRead is available and carry the owned candidate to the old valid handoff. Do not retain a borrow of the mutable constructor or parsed.source across the old statements. For S6, use the still-live actual context after its last old source/result/registry/route/summary operation. For S7, retain the actual observer and independent expected constructor holder from the production caller's live context alongside its already selected group binding list.

The eight-argument field_span_runs final operand becomes Option of the tuple: actual binding slice, optional borrowed FieldInputReadObserver, optional borrowed actual expected completion-holder Arc. Only caller21047 supplies these last two from its live read context. Existing test61614 and ordinary None retain None. A supplied binding list with observer None still assigns the same old producers and creates no pairing candidate. If one required observation/holder component is absent, there is no new enrollment. Do not derive the expected holder from the final Field binding and then compare it with itself.

No other read/writer/source call is added. Output/scoped/normalization contexts remain observer None unless their actual original reader supplies it under COMPLETE3. F405 Some numeric parent and observation None preserves the same parent, not an enrollment or independent account. Initial root callbacks still finish once, resolve actual pending records once and preserve unsupported/missing instruction-child refusal.

## Pair-stage accounting and failed prefixes

Original pending_pair_visits still counts one actual selected pairing attempt at its stage, including unqualified attempts. It does not count again at enroll. Original raw_weak_holds/pending_pair_entries/raw_view_entries occur only when those real actions now execute after the old handoff. Existing observer_arc_copies and completion_holder_arc_holds count the candidate's actual state/holder clones, even if an old Result later fails. Moving those owned handles into the existing index is not another clone. None is not an allocation.

Add pair_stage_visits for actual preparation and consume/revalidation operations, and pair_stage_storage_bytes for each actually created logical candidate's sizeof. This is retained metadata-object storage, not compiler stack or malloc/RSS. It preserves work before an old Err without creating an early Weak. Candidate discard is not a metadata reset or source renewal. The actual failed-prefix state remains available through the same out observation.

## Q1748 complete receipt validation work

All original31 usize names/definitions and sticky invalid remain exactly as COMPLETE-WORK3. The updated table copies each definition unchanged and appends nine named actual units. The public FieldInputReadWork now has40 usize fields and invalid:bool. This is a prospective change to an unimplemented doc-hidden public snapshot, with explicit API/schema/HLD disclosure. It does not modify a current callable artifact or grant quota.

| New member | Real operation |
|---|---|
| pair_stage_visits | Preparation or consume operation actually reached, as above |
| pair_stage_storage_bytes | Actual logical candidate object size when created |
| receipt_candidate_control_visits | Every actual constructor-control candidate inspected by partition-point/take-while/all predicates or complete_selected's loop, INCLUDING superseded, unselected and stopping candidates |
| receipt_layout_copy_entries | Actual Range records copied by the layout clone. Observe its existing length at that actual bulk clone, without another traversal |
| receipt_layout_test_visits | Each actually evaluated layout equality/containment range predicate, including any short-circuit failure |
| receipt_match_candidate_visits | Each actually evaluated observation.controls candidate in complete_selected, including origin=None, mismatch, late match and no match |
| receipt_temporary_capacity_bytes | Actual temporary cloned-layout/selected-index/work-stack/local-index/completed-descriptor backing capacity and payload, separate from final receipt storage |
| receipt_operation_arc_copies | Actual constructor/input/control/completed-observation Arc clones inside the receipt operation, excluding read-state and read-index holds already counted by original units |
| receipt_metadata_visits | Actual receipt-local frame/work-stack/index/temporary descriptor operations and unsupported-frame observations reached, not inferred CPU/hash/allocator internals |

For complete_selected3257, account layout copy entries and its actual Vec capacity immediately after the actual clone and before completed_observation can return None. Count every constructor-control iteration at3270 BEFORE superseded/range filtering. Count each layout containment predicate3272 where it actually executes. Count every actual observed-control search candidate3283 before testing its origin, including unsuccessful candidates. Keep original receipt_control_visits for actually selected original origins and receipt_opening_visits for their real opening/path entries. No unit is silently broadened to make a missing scan disappear.

For append_input2671 and append_field_source2758, observe the actual partition-point, take-while and identity predicates at their existing evaluations. Count each tested constructor candidate, including the boundary candidate that terminates selection. The temporary selected-index Vec and mixed-layout metadata must be charged at their real capacity growth. Final receipt pieces/controls/openings retain original units and capacity classification. Do not replay any predicate or scan to measure it.

The single new endpoint's reused receipt recorder gets an optional private input_read_work:Arc<Mutex<FieldInputReadState>> handle. Existing FieldProducerRecorder::new initializes it None in its one Self initializer. All old writer/parser recorder construction continues None. Only retained_input_observation attaches its actual read state, after releasing the read membership guard. The extra handle is numeric observation, not F405 Body work or a Source/account. Its clone is the existing observer_arc_copies unit. No new observer allocation or callback is created for ordinary None recorder use.

Instrument the reused append_input, append_field_source, finish_frame2962, record_control3065, complete_selected3257, completed_observation3512 and intern_input2578 at their reached operations. New updates are inactive when that handle is None. A leaf update locks the state only to perform checked numeric changes, then releases it before recursion, allocation, old producer calls or another observation. Never call recorder logic or work while holding the state mutex. Native last-work merging still snapshots first and locks its baseline afterward. No nested state/recorder lock cycle is selected.

Temporary capacity includes actual cloned layout and selected-index vectors, complete-frame flags, local frame stack and per-frame origin descriptors, input-descriptor and local-index tables, completed-observation cache and its interval/control/opening vectors, and concrete temporary descriptor payloads. Count actual capacity growth times the concrete element type, plus actual descriptor payload when allocated. Do not count stack size, allocator overhead or RSS. If a nested allocation is already included in final receipt_capacity_bytes, exclude it here. Arc holds count in receipt_operation_arc_copies, not as cloned payload bytes. Moves into a final receipt are not new allocations.

The small optional private recorder field genuinely enlarges that containing type. Existing sizeof-based lower producer observations must report its truthful current size, not a frozen historical total. Its pointer/header must not also be invoiced as new backing storage if an existing whole-object unit already counted it. Old quota/admission predicates, original producer algorithms and ordinary None outcomes do not change. No speculative maximum or exact allocator total is claimed.

All counts occur at actual incurrence, before a later None/refusal. On a missing observation after the layout clone, those copy/capacity units survive. A malformed unsupported Frame in an input recipe records its actual metadata visit before the unchanged decline. Default/out observation access and already selected sticky invalid behavior remain, including old Err propagation and no live-state reset. No global bill from final success, counting traversal or per-Field constructor replay is permitted.

## Exact Native and API closure

F387GuardWork still adds ONE typed input_read subrecord, now the exact40+1 schema. Its one explicit TLS initializer uses all zero numbers and invalid=false. Default resets reset only the aggregate, never a live observation's membership/cumulative work. All actual reader-error/enrollment/receipt/final-work handoffs delta-merge the complete new schema with checked subtraction and sticky invalid. None of the original31 fields is removed or repurposed. Original94 and separately adopted Q1724 new11 remain distinct, with unchanged meaningful G/P equations and actual epoch applicability. Do not flatten the expanded subrecord and call it old94 or old31-complete.

No public endpoint signature from COMPLETE3 changes. The only new private call transport is the simple body output candidate, the owned stage/enroll operations and the grouped final tuple's genuine observer/expected-holder operands. Seven semantic pairing sites, seven preparations and FOUR finalization call expressions are the exact new census. Other COMPLETE3 cursor/output/producer/root/DocumentModel/parser-span/part-map/API/HLD census remains mandatory and unchanged. Source41 remains the baseline, not a built implementation.

## Directed discrimination and next phase

Retain every original input and semantic oracle. Extend existing carriers only:

* Ordinary observed complex construction with publication_local_start=None and publication_sources=None must reach the old successful model/registry path with the get_mut barrier intact. Assert an actual post-barrier Weak association and original metadata. Prove no new early COW/replace-get_mut or raw Vec copy.
* Pair active simple S1..S4 with old registry failure and actual normal success. Failed registry has staged-prefix work but no new Weak/index entry. Valid success enrolls once after that same old Result.
* Genuine grouped source must reach the end of its mutable borrow and registry/publication block before enrollment. Preserve actual group slot/whole-Run geometry and original private-source ownership.
* Keep selected receipt/Field unchanged while adding independently admitted unrelated constructor controls. Assert increased candidate-control visits, unchanged selected-origin count and exact source permission. No final-contents-only estimate qualifies.
* Use an actual multi-range selected layout and actual late/no observed match. Assert each evaluated range/search visit, real early stopping, and unchanged result/proof semantics.
* Reach a refusal after the actual layout clone. Assert nonzero actual copy entries and cloned-layout capacity survive, while later unvisited scans remain zero. Preserve the exact old metadata decline and no published receipt.
* Preserve old scalar/error/Raw-input-versus-result/group/missing child/foreign/equal-byte/stale-Weak/current-model/Body-parent controls. Check all40 labeled units and invalid=false for complete positive work claims, plus honest failed prefixes and exact source restoration.

Different genuine affected contract review must assess this full narrow amendment with COMPLETE3, then Root may adopt it canonically before any source grant. Both active product writer leases remain unaffected. No implementation, runtime, HLD/status/sole-plan mutation or self-approval follows from this material.


### Incorporated retained-input material, Q1748-AMENDMENT2.md

# Q1748 amendment2: observable temporary storage units

NORMAL prospective remediation of retained-input enrollment contract pass2 D1 only. That report, COMPLETE3, amendment1 and their manifests remain immutable. Q1747 timing is unchanged and has prospective review closure. This document is not adoption, independent approval, implementation or runtime qualification. Current metadata-adopted contract356404 and its original0da input prefix remain the reference, with retained-input enrollment still unapproved. Read this with Q1748-WORK2.json. No collection, parser, getter, serializer, Source authority, quota or old Result changes are selected.

## Exact correction and public schema

This paragraph supersedes only amendment1 line55, its temporary-storage prescription at line67, the corresponding WORK1 temporary-capacity definition and the40-member total. The actual input_slots and completed_observations are BTreeMaps, not the observation's separate HashMaps. Their API supplies logical entries, not backing capacity. Neither len times pair size nor size_of BTreeMap can describe allocated tree-node capacity. No such measurement is required or claimed.

Preserve all original31 numeric member definitions exactly. Preserve all nine amendment1 numeric member names and the eight unaffected definitions exactly. Correct receipt_temporary_capacity_bytes to include only observable actual temporary Vec and HashMap capacity growth times their actual concrete element type size. This includes cloned layout, selected-index and work-stack vectors and applicable nested descriptor vectors. It excludes BTreeMap storage, separately allocated descriptor objects, final receipt storage, already billed whole-object headers and opaque allocator overhead. On an actual clone, use the new vector's real returned capacity rather than assuming source capacity. On actual growth use checked positive capacity delta, not final length or a guessed reserve amount.

Add these three public usize members to FieldInputReadWork:

| Member | Exact unit |
|---|---|
| receipt_temporary_tree_entries | Actual newly installed logical receipt-local BTreeMap entries, cumulatively at the real construction/insertion operation |
| receipt_temporary_tree_payload_bytes | Checked installed-entry count times size_of of that map's concrete (K,V) pair. Nominal logical pair payload, including pair layout padding |
| receipt_temporary_descriptor_payload_bytes | Actual separately allocated temporary descriptor object's concrete size at construction, excluding its nested allocations and Arc control block |

The exact public snapshot is now **43 usize members plus sticky invalid:bool**. Q1748-WORK2.json is the complete labeled schema, not just a partial extension. No public callable signature changes from COMPLETE3/amendment1. This remains an explicit additive doc-hidden public struct-literal/API/SemVer migration. The original Native old94 and separate adopted metadata11 are not renamed, flattened or represented by this43-member aggregate. Existing sizeof-derived measurements truthfully reflect any actually enlarged containing type, without a second charge for the same header.

## Actual producers and once-only measurement

Source references in this section are the immutable Source41 matching lower text.rs references authenticated by the ended pass2 review. They do not refer to current Root text.rs, which is a different lower source epoch. Reauthenticated frozen `.claude/scratch/F-X387-Source41-lower-text-reference-20261201/text.rs`, 2720138B/SHA-256 `9cd339f3badc44d62d4f1f673718b2a5e9bf724547d5b7426a01ddcc60b28674`, and read these actual operations. The earlier pass2 pins remain normative for the full source epoch. No moving worker source is adopted by this document.

The two concrete maps are FieldProducerRecorder.completed_observations at text.rs2543, whose type is BTreeMap<usize,Arc<FieldProducerCompletedObservation>>, and input_slots at text.rs2551, whose type is BTreeMap<usize,usize>. The original bulk input_slots collect is text.rs2568, individual insertion is text.rs2588 and completed cache insertion is text.rs3724. Preserve these collections and their current algorithms.

At the existing bulk collect, observe the newly returned map len immediately after that construction and before any later old operation or possible metadata decline. Its actual site is the original FieldProducerRecorder::new construction. Ordinary new continues with observer None. At retained_input_observation, the selected recorder construction handback attaches the already held numeric handle and records this just-completed bulk construction immediately, before the first subsequent recorder operation or metadata decline. This existing new constructor returns Self, not a fallible Result, and its remaining initializers perform no observation-dependent decline. Do not wait until complete_selected or an endpoint success. No initial index is reconstructed or revisited. The same immediate construction handback retains amendment1 accounting of actual just-created Vec capacities and bulk Arc copies, with no new XML/source reads. Multiply that same scalar by size_of<(usize,usize)> with checked arithmetic. This is a bulk construction's actual installed logical entries, analogous to observing the returned length at an actual bulk clone. It is not an endpoint-success invoice, estimate of candidate comparisons or second traversal. It requires no keys scan, contains_key call or replay of the original iterator. Actual traversal work remains in receipt_metadata_visits at its already selected original evaluations. A duplicate input in the original collect does not fabricate an extra retained entry or tree-capacity claim.

At each existing individual insert, consume the actual insert's replaced-value result to distinguish new entry from replacement. None adds one tree entry and the corresponding concrete pair payload. Some adds no new logical entry or pair payload. Do not introduce an extra lookup to classify insertion. Preserve the original replacement/drop behavior and original lookup multiplicity. For completed_observations use size_of<(usize,Arc<FieldProducerCompletedObservation>)>. The Arc handle in that pair is included once as pair payload. The separately allocated completed-observation object is not inside that handle.

At the actual allocation of a fresh FieldProducerCompletedObservation in completed_observation (text.rs3512..3724), charge its concrete object size once in receipt_temporary_descriptor_payload_bytes immediately after that allocation, before the cache insert and any later failure. The actual source combines Arc::new inside insert at lines3724..3731. A local temporary can expose that already executing allocation and returned insert status without replay, changing collection or adding a substantive operation. Preserve construction before insertion and all original validation before that construction. Its owned interval/control/opening Vec backing capacities are separately charged when actually allocated under receipt_temporary_capacity_bytes, unless already classified as final receipt storage by the original rule. The object's inline Vec headers are in its object size and are not billed again as capacity. A cache hit or Arc clone adds no object payload. Existing receipt_operation_arc_copies observes actual Arc copies, including a clone later dropped. Cache entry insertion is a distinct logical pair and is not a second object allocation.

Apply the same partition to any other selected temporary standalone descriptor allocation from amendment1: separately allocated object payload here, observable nested Vec/HashMap capacity there. An inline value in an already billed frame/vector/tree pair has no additional standalone object charge. No stack-size invoice is added. Moves into final receipts are not new allocation or copying. Existing original receipt_capacity_bytes remains responsible for its original final receipt vectors/paths, with no duplicate temporary bill for those same allocations.

Unknown tree-node allocation, spare tree slots, B-tree search/rotation internals, Arc allocation control-block bytes, allocator rounding/headers and RSS remain explicitly **unknown**. The logical pair field is useful storage evidence but must never be labeled actual tree heap capacity, total allocation or total memory. Observable HashMap capacity likewise keeps its existing nominal entry-storage definition, rather than claiming exact allocator bytes. None of these counters is an allowance or physical Source proof.

## Prefix, observer and caller closure

All above updates require the already selected optional recorder input_read_work handle. Ordinary recorder None stays inactive, with no new allocation or numeric callback. Do not attach another observer or read root. The existing retained_input_observation endpoint attaches the real same-read handle only after the old membership lock is released. Leaf numeric updates retain checked arithmetic and sticky invalid with no old Result replacement. On overflow do not saturate, wrap, refund, invent a larger budget or grant proof. Reuse and poison semantics remain COMPLETE3/amendment1.

Observe each actual completed storage operation before the next operation capable of returning None or old Err. A later unsupported-frame decline, missing completion, no-match or foreign-source refusal retains this prefix. A branch that returns before an insertion/object construction leaves its corresponding units zero. Allocation panic is not converted into a new product Result or given a fabricated post-panic snapshot. No final-cache traversal or reconstructed bill is permitted. Existing locks remain leaf checked-number updates only, outside allocation, recursion and old producer calls.

Migrate all43 members together in the existing single input_read subrecord: public definition/default/derives, explicit TLS zero initializer, aggregate-only default reset, complete read snapshot and checked delta merge at endpoint old-error handoff, enrollment, retained_input_observation and final guard-work snapshot. The same original caller census applies. There is no new endpoint or actual input read. Zeroing a live observation remains forbidden. Delta subtraction is checked per member, invalid is sticky OR and successful repeated merges add only the newly incurred prefix. Tests and Native literals must not stop at the historical31 or40 labels.

## Directed controls and review boundary

Retain every original input/proof/error and all nine amendment1 scan controls. Extend their existing work assertions, not their accepted grammar or selected receipt:

* Exercise bulk local-index construction, then an already existing early receipt decline. Read the actual installed-entry and pair-payload prefix before any later cache/object work. Do not learn a constant from the implementation output or claim tree capacity.
* Hold the selected owner/receipt fixed while independently admitted unrelated inputs grow the local index. Assert corresponding logical entry/pair-payload growth and unchanged permission/result. Preserve actual candidate/search units independently.
* Reach new completed-cache insertion, cache hit and any actually reachable existing-key replacement. Assert one pair charge for a new key, no second pair/object charge for a hit, and actual clone/visit units where those operations occur. Do not invent a production replacement route solely for a test.
* Reach fresh completed descriptor construction followed by a later existing decline. Its concrete object payload and already incurred nested-vector capacity survive. A branch declining before that construction reports zero for that later work.
* Retain the post-layout-clone refusal control. Its real copied entries/capacity remain observed even when no tree insertion occurs. Preserve unselected controls, multiple layout predicates and late/no-match searches as separate actual evaluations.
* Complete positive measurement claims require all43 labeled values plus invalid=false, original G/P acquisition equations and exact source epoch. Failed prefixes keep exact old outcome and honest unvisited zeros. Source-restored sensitivities and all original strict missing-child/foreign/role/currentness controls remain unchanged.

This is a narrow source-free proposed remedy for the remaining Q1748 storage-unit defect. Original31 and the nine added actual scan/metadata units remain present. Whole mechanism review applicability outside this correction stays subject to its genuine prior findings and explicit phase boundaries. A different genuine affected contract review and Root canonical adoption are still required before implementation. No Rust candidate, helper, compiler/native execution, HLD/status/sole-plan modification or self-approval is authorized here.


### Incorporated exact retained-input schema or epoch census, Q1748-WORK2.json

```json
{
  "status": "prospective Q1748 amendment2, unadopted and unimplemented",
  "original_manifest": "adb7000b45f1a2d407981bea516c04ddfd65368a405a85706dd0e4da4659c558",
  "original31_fields_and_invalid_unchanged_by_name": true,
  "derive": [
    "Clone",
    "Copy",
    "Default",
    "Debug",
    "PartialEq",
    "Eq"
  ],
  "fields": [
    {
      "name": "root_attempts",
      "type": "usize",
      "unit": "One observed endpoint attempt, including reuse, before old admission; inactive ordinary endpoint zero."
    },
    {
      "name": "root_states",
      "type": "usize",
      "unit": "Actual state allocation after successful old admission only."
    },
    {
      "name": "root_state_storage_bytes",
      "type": "usize",
      "unit": "Actual size_of FieldInputReadState at state creation only. Each table/Vec capacity is charged in its distinct capacity field, never here."
    },
    {
      "name": "observer_arc_copies",
      "type": "usize",
      "unit": "Actual lower state Arc clones at cursor/output/producer/selection handoff, including copies dropped before later error."
    },
    {
      "name": "constructor_completions",
      "type": "usize",
      "unit": "Actual old finish result callbacks visited once, including failed or missing completed roots."
    },
    {
      "name": "constructor_entries",
      "type": "usize",
      "unit": "Actual distinct completed constructor index entries inserted."
    },
    {
      "name": "constructor_capacity_bytes",
      "type": "usize",
      "unit": "Actual constructor HashMap capacity growth times concrete entry size; nominal element storage, not exact allocator bytes."
    },
    {
      "name": "constructor_arc_holds",
      "type": "usize",
      "unit": "Actual retained constructor Arc clones, counted at clone before fallible insertion."
    },
    {
      "name": "pending_pair_visits",
      "type": "usize",
      "unit": "Actual seven-site pairing attempts, including unqualified/stale/duplicate aliases."
    },
    {
      "name": "pending_pair_entries",
      "type": "usize",
      "unit": "Actual stored holder-slot-view pending records."
    },
    {
      "name": "pending_pair_capacity_bytes",
      "type": "usize",
      "unit": "Actual pending HashMap and nested Vec capacity growth times actual entry size."
    },
    {
      "name": "completion_holder_arc_holds",
      "type": "usize",
      "unit": "Actual retained holder Arc clones before any later failure."
    },
    {
      "name": "raw_weak_holds",
      "type": "usize",
      "unit": "Actual Weak creation or cloning at source-pairing handoff."
    },
    {
      "name": "raw_weak_upgrades",
      "type": "usize",
      "unit": "Actual Weak upgrade attempts when resolving or validating current view."
    },
    {
      "name": "raw_view_entries",
      "type": "usize",
      "unit": "Actual resolved constructor-slot-source identity entries."
    },
    {
      "name": "raw_view_capacity_bytes",
      "type": "usize",
      "unit": "Actual final view HashMap capacity growth times entry size."
    },
    {
      "name": "retained_source_storage_bytes",
      "type": "usize",
      "unit": "Actual source allocation size and current raw Vec capacity first retained by a Weak, once per distinct allocation; nominal retention footprint, not a copy or RSS."
    },
    {
      "name": "input_entries",
      "type": "usize",
      "unit": "Actual unique input owner plus same-read placement entries."
    },
    {
      "name": "input_capacity_bytes",
      "type": "usize",
      "unit": "Actual input membership/placement HashMap capacity growth times concrete entry size."
    },
    {
      "name": "input_owner_arc_holds",
      "type": "usize",
      "unit": "Actual retained input-owner Arc clones at index insertion."
    },
    {
      "name": "completion_pair_visits",
      "type": "usize",
      "unit": "Actual pending records visited on same-holder completion, once per record."
    },
    {
      "name": "identity_lookups",
      "type": "usize",
      "unit": "Actual constructor, holder, raw-view and input index lookups; no estimated scan cost."
    },
    {
      "name": "placement_piece_visits",
      "type": "usize",
      "unit": "Actual known same-read input placement pieces visited while enrolling or projecting."
    },
    {
      "name": "placement_capacity_bytes",
      "type": "usize",
      "unit": "Actual owned placement Vec capacity growth times piece size."
    },
    {
      "name": "receipt_calls",
      "type": "usize",
      "unit": "Actual retained_input_observation calls, including refusal."
    },
    {
      "name": "receipt_piece_visits",
      "type": "usize",
      "unit": "Actual recipe Input/Generated pieces visited by append_field_source/finish_frame/complete_selected."
    },
    {
      "name": "receipt_control_visits",
      "type": "usize",
      "unit": "Actual selected constructor control origins visited, including later refusal."
    },
    {
      "name": "receipt_opening_visits",
      "type": "usize",
      "unit": "Actual selected opening/path origin entries visited, including later refusal."
    },
    {
      "name": "receipt_capacity_bytes",
      "type": "usize",
      "unit": "Actual newly built receipt Vec capacities and copied path/String capacities at their incurrence, preserving failed prefix."
    },
    {
      "name": "metadata_refusals",
      "type": "usize",
      "unit": "Actual metadata qualification declines; never a quota or permission."
    },
    {
      "name": "observation_reuses",
      "type": "usize",
      "unit": "Actual endpoint reuse attempts, invalidating metadata without replacing old reader Result."
    },
    {
      "name": "pair_stage_visits",
      "type": "usize",
      "unit": "One actual Weak-free candidate preparation or consume/final-validation operation reached; old pending_pair_visits still counts the one selected pairing attempt at preparation."
    },
    {
      "name": "pair_stage_storage_bytes",
      "type": "usize",
      "unit": "Actual size_of FieldInputPairCandidate for each logical candidate created and retained to the old handoff; not compiler stack size, allocation/RSS or a copy of FieldSource."
    },
    {
      "name": "receipt_candidate_control_visits",
      "type": "usize",
      "unit": "Each actual constructor-control predicate/loop candidate inspected by append_input/append_field_source/complete_selected, including partition-point tests, stop candidates, superseded and unselected controls."
    },
    {
      "name": "receipt_layout_copy_entries",
      "type": "usize",
      "unit": "Actual Range entries copied by the selected layout Vec clone, recorded from its actual len at that copy; no counting traversal."
    },
    {
      "name": "receipt_layout_test_visits",
      "type": "usize",
      "unit": "Each actually evaluated layout-range equality/containment predicate, including short-circuit failures and the complete_selected any search."
    },
    {
      "name": "receipt_match_candidate_visits",
      "type": "usize",
      "unit": "Each actually evaluated observed-control candidate in complete_selected origin matching, including origin=None, mismatches, late match and no match."
    },
    {
      "name": "receipt_temporary_capacity_bytes",
      "type": "usize",
      "unit": "Actual positive temporary Vec and HashMap backing-capacity growth times concrete element type size at the reached allocation/copy. Excludes BTreeMap entries and unknown node capacity, standalone descriptor-object payload, final receipt storage and already billed containing headers."
    },
    {
      "name": "receipt_operation_arc_copies",
      "type": "usize",
      "unit": "Actual constructor/input/control/completed-observation Arc clones during the receipt operation, excluding read-state observer clones and read-index retention already counted by original units."
    },
    {
      "name": "receipt_metadata_visits",
      "type": "usize",
      "unit": "Actual receipt-local frame/work-stack, local input/completion index, temporary interval/control append and unsupported-frame observation operations reached; no claim about CPU/hash/allocator internals."
    },
    {
      "name": "receipt_temporary_tree_entries",
      "type": "usize",
      "unit": "Actual new logical entries installed in receipt-local input_slots and completed_observations BTreeMaps. For the original bulk collect, observe the returned map len immediately when that construction completes. For an existing individual insert, use its actual returned replaced-value status: None installs one entry, Some installs zero new entries. Cumulative installation work, not final endpoint length or allocator capacity."
    },
    {
      "name": "receipt_temporary_tree_payload_bytes",
      "type": "usize",
      "unit": "For each same new BTreeMap entry, size_of of the concrete (K,V) pair: (usize,usize) for input_slots and (usize,Arc<FieldProducerCompletedObservation>) for completed_observations. Nominal logical pair payload including its language layout padding, not B-tree node allocation, reserved slots or exact heap bytes."
    },
    {
      "name": "receipt_temporary_descriptor_payload_bytes",
      "type": "usize",
      "unit": "Actual concrete standalone temporary descriptor object size at its reached heap construction, including FieldProducerCompletedObservation when actually allocated. Excludes Arc control blocks, tree pair slots, all nested Vec/HashMap backing storage and any containing object already charged by an existing whole-object unit. Arc clones and cache hits allocate no descriptor payload."
    },
    {
      "name": "invalid",
      "type": "bool",
      "unit": "Sticky metadata-invalid state from overflow/poison/conflict/reuse/failed completion, no old Result change."
    }
  ],
  "numeric_fields": 43,
  "sticky_bool_fields": 1,
  "original_rules": [
    "All numeric fields default zero; invalid defaults false. No reset method on live observation.",
    "All additions, capacity products and snapshot delta subtraction are checked. Invalid is sticky OR; receiver can report invalid=true on inaccessible poisoned state without granting proof.",
    "FieldInputReadObservation.work is available in all builds and after old Err. No cfg(test)-only lower type in Native API.",
    "Endpoint records out receiver prefix on old Err before propagating that exact Err. Successful enrollment tracks last merged snapshot and merges only actual checked deltas at each handoff.",
    "F387GuardWork adds exactly one typed input_read aggregate; old 94 numeric fields and their meanings, old 15 independent acquisition labels and quota predicates do not change.",
    "TLS explicit initializer comparison.rs214 supplies literal zero fields/invalid=false where Default is not const. Existing derived/default resets zero aggregate only, not live read membership/work.",
    "Read entry points: endpoint old error handoff; successful enrollment installation; retained_input_observation handoff; final actual guard work snapshot. No new XML or source read.",
    "Actual lower observers use the same state mutex only after cloning outside it. Native read snapshot and merge do not invoke Clone or lower callback while holding either mutex.",
    "Native part and enrollment Arc copies use existing meaningful Native metadata units, never lower observer_arc_copies for the same copy. Capacity is concrete entry storage, not exact allocation or RSS.",
    "Weak retention can change Arc::make_mut owner-allocation behavior. Report source retention footprint separately, never as a newly observed allocation or raw copy. With one strong owner, Weak disassociation moves FieldSource without cloning its raw Vec. With multiple strong owners, the old path already clones. No exact allocator or RSS qualification is claimed by this metadata schema."
  ],
  "new_rules": [
    "All original field definitions/units remain exact. The new nine units are additional actual metadata work, never quota or Source authority.",
    "Every new loop update is inside the actual reached operation; no second traversal or final-success invoice. Temporary clone storage is observed before a later None.",
    "The single Native input_read subrecord now has43 usize fields plus invalid. Old94 and Q1724 separate new11 retain their independent units and equations.",
    "Amendment2 corrects only the unobservable temporary BTreeMap capacity/payload prescription. All original31 definitions and eight other amendment1 field definitions remain byte-exact. All nine amendment1 names remain. The three explicit additional units distinguish logical tree entries, nominal pair payload and standalone descriptor objects from observable capacity."
  ]
}
```


### Incorporated exact retained-input schema or epoch census, COMPLETE-CENSUS3.json

```json
{
  "status": "proposed complete migration census, not implementation or runtime",
  "frozen_source": "43d8dc8d0d2c4b30e33f8f8a42f30511a22b5b6c80cad47c3be9e31ac70e0ef3",
  "transport_occurrences": {
    "WordParagraphReadOutput": [
      {
        "path": "crates/rdocx-oxml/src/placeholder.rs",
        "line": 3012,
        "text": "crate::text::WordParagraphReadOutput {"
      },
      {
        "path": "crates/rdocx-oxml/src/footnotes.rs",
        "line": 325,
        "text": "crate::text::WordParagraphReadOutput {"
      },
      {
        "path": "crates/rdocx-oxml/src/comments.rs",
        "line": 314,
        "text": "crate::text::WordParagraphReadOutput {"
      },
      {
        "path": "crates/rdocx-oxml/src/table.rs",
        "line": 3760,
        "text": "let output = crate::text::WordParagraphReadOutput {"
      },
      {
        "path": "crates/rdocx-oxml/src/document.rs",
        "line": 14914,
        "text": "let output = crate::text::WordParagraphReadOutput {"
      },
      {
        "path": "crates/rdocx-oxml/src/text.rs",
        "line": 17628,
        "text": "WordParagraphReadOutput {"
      },
      {
        "path": "crates/rdocx-oxml/src/text.rs",
        "line": 17639,
        "text": "WordParagraphReadOutput {"
      },
      {
        "path": "crates/rdocx-oxml/src/text.rs",
        "line": 22739,
        "text": "WordParagraphReadOutput {"
      },
      {
        "path": "crates/rdocx-oxml/src/text.rs",
        "line": 26570,
        "text": "WordParagraphReadOutput {"
      },
      {
        "path": "crates/rdocx-oxml/src/text.rs",
        "line": 26640,
        "text": "WordParagraphReadOutput {"
      },
      {
        "path": "crates/rdocx-oxml/src/text.rs",
        "line": 26794,
        "text": "WordParagraphReadOutput {"
      },
      {
        "path": "crates/rdocx-oxml/src/text.rs",
        "line": 26849,
        "text": "let WordParagraphReadOutput {"
      },
      {
        "path": "crates/rdocx-oxml/src/text.rs",
        "line": 26875,
        "text": "WordParagraphReadOutput {"
      },
      {
        "path": "crates/rdocx-oxml/src/text.rs",
        "line": 26895,
        "text": "let WordParagraphReadOutput {"
      },
      {
        "path": "crates/rdocx-oxml/src/revision.rs",
        "line": 2462,
        "text": "crate::text::WordParagraphReadOutput {"
      },
      {
        "path": "crates/rdocx-oxml/src/revision.rs",
        "line": 2527,
        "text": "crate::text::WordParagraphReadOutput {"
      },
      {
        "path": "crates/rdocx-oxml/src/content_control.rs",
        "line": 3386,
        "text": "crate::text::WordParagraphReadOutput {"
      }
    ],
    "FieldProducerRead": [
      {
        "path": "crates/rdocx-oxml/src/text.rs",
        "line": 4565,
        "text": "FieldProducerRead {"
      },
      {
        "path": "crates/rdocx-oxml/src/text.rs",
        "line": 4686,
        "text": "FieldProducerRead {"
      },
      {
        "path": "crates/rdocx-oxml/src/text.rs",
        "line": 4785,
        "text": "FieldProducerRead {"
      },
      {
        "path": "crates/rdocx-oxml/src/text.rs",
        "line": 11207,
        "text": "constructor.as_mut().map(|constructor| FieldProducerRead {"
      },
      {
        "path": "crates/rdocx-oxml/src/text.rs",
        "line": 11241,
        "text": "constructor.as_mut().map(|constructor| FieldProducerRead {"
      },
      {
        "path": "crates/rdocx-oxml/src/text.rs",
        "line": 11269,
        "text": "let mut context = FieldProducerRead {"
      },
      {
        "path": "crates/rdocx-oxml/src/text.rs",
        "line": 26857,
        "text": "let producer = Some(FieldProducerRead {"
      },
      {
        "path": "crates/rdocx-oxml/src/text.rs",
        "line": 40389,
        "text": "Some(FieldProducerRead {"
      },
      {
        "path": "crates/rdocx-oxml/src/text.rs",
        "line": 42113,
        "text": "let read = FieldProducerRead {"
      },
      {
        "path": "crates/rdocx-oxml/src/revision.rs",
        "line": 1526,
        "text": ".map(|constructor| crate::text::FieldProducerRead {"
      },
      {
        "path": "crates/rdocx-oxml/src/revision.rs",
        "line": 1545,
        "text": "crate::text::FieldProducerRead {"
      },
      {
        "path": "crates/rdocx-oxml/src/revision.rs",
        "line": 1574,
        "text": ".map(|constructor| crate::text::FieldProducerRead {"
      },
      {
        "path": "crates/rdocx-oxml/src/revision.rs",
        "line": 1615,
        "text": ".map(|constructor| crate::text::FieldProducerRead {"
      },
      {
        "path": "crates/rdocx-oxml/src/content_control.rs",
        "line": 2550,
        "text": "crate::text::FieldProducerRead {"
      }
    ],
    "ControlSourceCursor": [
      {
        "path": "crates/rdocx-oxml/src/document.rs",
        "line": 3397,
        "text": "Ok(ControlSourceCursor {"
      },
      {
        "path": "crates/rdocx-oxml/src/document.rs",
        "line": 3670,
        "text": "ControlSourceCursor {"
      },
      {
        "path": "crates/rdocx-oxml/src/document.rs",
        "line": 3783,
        "text": "ControlSourceCursor {"
      }
    ]
  },
  "fixed_sites": {
    "cursor_self_builders": [
      3440,
      3747
    ],
    "cursor_bind_capture_callers": {
      "content_control.rs": [
        2618
      ],
      "text.rs": [
        26559
      ],
      "placeholder.rs": [
        2995
      ]
    },
    "producer_inherit": {
      "text.rs": [
        4565,
        4686,
        4785,
        26857
      ],
      "content_control.rs": [
        2550
      ]
    },
    "producer_none": {
      "text.rs": [
        11207,
        11241,
        11269,
        40389,
        42113
      ],
      "revision.rs": [
        1526,
        1545,
        1574,
        1615
      ]
    },
    "initial_factories": {
      "document.rs": [
        14934,
        15042
      ],
      "table.rs": [
        3780,
        3886,
        4411,
        5062
      ],
      "comments.rs": [
        309
      ],
      "footnotes.rs": [
        320
      ],
      "header_footer.rs": [
        276
      ]
    },
    "initial_control_preparation_tuple": {
      "document.rs": [
        15042
      ],
      "table.rs": [
        3886,
        4411,
        5062
      ]
    },
    "core_callers_document": [
      7805,
      15425
    ],
    "admitted_wrapper_callers_document": [
      8840,
      15413
    ],
    "paragraph_output_move": [
      26849,
      26875,
      26895
    ],
    "paragraph_output_explicit_none": [
      26794
    ],
    "parser_coordinates_self_builders": [
      10376,
      10425
    ],
    "document_model": {
      "definition": 9343,
      "clone": 9352,
      "unproved": 9365,
      "opening_pair": 9372,
      "into_inner": 9388,
      "deref_mut": 9401,
      "eq": 9408,
      "debug": 9415,
      "default": 9421,
      "opening_pair_callers": [
        32434,
        104809,
        104810
      ],
      "part_lookup": 32070,
      "same_old_reader": 32128
    },
    "native_work_explicit_tls_initializer": 214
  },
  "native_source_snapshots_literals": [
    {
      "path": "crates/rdocx/src/comparison.rs",
      "line": 16487,
      "text": "let mut snapshots = SourceSnapshots {",
      "occurrence_kind": "literal"
    },
    {
      "path": "crates/rdocx/src/comparison.rs",
      "line": 17186,
      "text": "let mut snapshots = SourceSnapshots {",
      "occurrence_kind": "literal"
    },
    {
      "path": "crates/rdocx/src/comparison.rs",
      "line": 18066,
      "text": "struct SourceSnapshots {",
      "occurrence_kind": "declaration_or_method_header"
    },
    {
      "path": "crates/rdocx/src/comparison.rs",
      "line": 18112,
      "text": "impl SourceSnapshots {",
      "occurrence_kind": "declaration_or_method_header"
    },
    {
      "path": "crates/rdocx/src/comparison.rs",
      "line": 19373,
      "text": "let mut frame = SourceSnapshots {",
      "occurrence_kind": "literal"
    },
    {
      "path": "crates/rdocx/src/comparison.rs",
      "line": 21392,
      "text": "let mut frame = SourceSnapshots {",
      "occurrence_kind": "literal"
    },
    {
      "path": "crates/rdocx/src/comparison.rs",
      "line": 36749,
      "text": "let mut result_sources = SourceSnapshots {",
      "occurrence_kind": "literal"
    },
    {
      "path": "crates/rdocx/src/comparison.rs",
      "line": 42118,
      "text": "let mut frame = SourceSnapshots {",
      "occurrence_kind": "literal"
    },
    {
      "path": "crates/rdocx/src/comparison.rs",
      "line": 42344,
      "text": "fn f387_q1682_capture(document: &Document, role: usize, story: &str) -> super::SourceSnapshots {",
      "occurrence_kind": "declaration_or_method_header"
    },
    {
      "path": "crates/rdocx/src/comparison.rs",
      "line": 42349,
      "text": "let mut snapshots = SourceSnapshots {",
      "occurrence_kind": "literal"
    },
    {
      "path": "crates/rdocx/src/comparison.rs",
      "line": 43377,
      "text": "let mut snapshots = SourceSnapshots {",
      "occurrence_kind": "literal"
    },
    {
      "path": "crates/rdocx/src/comparison.rs",
      "line": 44103,
      "text": "let mut frame = SourceSnapshots {",
      "occurrence_kind": "literal"
    },
    {
      "path": "crates/rdocx/src/comparison.rs",
      "line": 44308,
      "text": "let mut frame = SourceSnapshots {",
      "occurrence_kind": "literal"
    },
    {
      "path": "crates/rdocx/src/comparison.rs",
      "line": 44471,
      "text": "let mut frame = SourceSnapshots {",
      "occurrence_kind": "literal"
    },
    {
      "path": "crates/rdocx/src/comparison.rs",
      "line": 44582,
      "text": "let mut inactive = SourceSnapshots {",
      "occurrence_kind": "literal"
    },
    {
      "path": "crates/rdocx/src/comparison.rs",
      "line": 45018,
      "text": "let mut sources = SourceSnapshots {",
      "occurrence_kind": "literal"
    },
    {
      "path": "crates/rdocx/src/comparison.rs",
      "line": 45286,
      "text": "let mut sources = SourceSnapshots {",
      "occurrence_kind": "literal"
    },
    {
      "path": "crates/rdocx/src/comparison.rs",
      "line": 45426,
      "text": "let mut sources = SourceSnapshots {",
      "occurrence_kind": "literal"
    },
    {
      "path": "crates/rdocx/src/comparison.rs",
      "line": 45633,
      "text": "let mut snapshots = SourceSnapshots {",
      "occurrence_kind": "literal"
    },
    {
      "path": "crates/rdocx/src/comparison.rs",
      "line": 45691,
      "text": "let mut snapshots = SourceSnapshots {",
      "occurrence_kind": "literal"
    },
    {
      "path": "crates/rdocx/src/comparison.rs",
      "line": 45897,
      "text": "let mut sources = SourceSnapshots {",
      "occurrence_kind": "literal"
    },
    {
      "path": "crates/rdocx/src/comparison.rs",
      "line": 45924,
      "text": "SourceSnapshots {",
      "occurrence_kind": "literal"
    },
    {
      "path": "crates/rdocx/src/comparison.rs",
      "line": 45929,
      "text": "SourceSnapshots {",
      "occurrence_kind": "literal"
    },
    {
      "path": "crates/rdocx/src/comparison.rs",
      "line": 49075,
      "text": "let mut source = SourceSnapshots {",
      "occurrence_kind": "literal"
    },
    {
      "path": "crates/rdocx/src/comparison.rs",
      "line": 49507,
      "text": "let mut checked_sources = SourceSnapshots {",
      "occurrence_kind": "literal"
    },
    {
      "path": "crates/rdocx/src/comparison.rs",
      "line": 50028,
      "text": "let mut checked_sources = SourceSnapshots {",
      "occurrence_kind": "literal"
    },
    {
      "path": "crates/rdocx/src/comparison.rs",
      "line": 54680,
      "text": "let mut snapshots = super::SourceSnapshots {",
      "occurrence_kind": "literal"
    },
    {
      "path": "crates/rdocx/src/comparison.rs",
      "line": 54906,
      "text": "let mut snapshots = super::SourceSnapshots {",
      "occurrence_kind": "literal"
    },
    {
      "path": "crates/rdocx/src/comparison.rs",
      "line": 54973,
      "text": "let mut snapshots = super::SourceSnapshots {",
      "occurrence_kind": "literal"
    },
    {
      "path": "crates/rdocx/src/comparison.rs",
      "line": 55025,
      "text": "let mut snapshots = super::SourceSnapshots {",
      "occurrence_kind": "literal"
    },
    {
      "path": "crates/rdocx/src/comparison.rs",
      "line": 57053,
      "text": "let mut frame = SourceSnapshots {",
      "occurrence_kind": "literal"
    },
    {
      "path": "crates/rdocx/src/comparison.rs",
      "line": 57825,
      "text": "let mut frame = SourceSnapshots {",
      "occurrence_kind": "literal"
    },
    {
      "path": "crates/rdocx/src/comparison.rs",
      "line": 58565,
      "text": "let mut snapshots = SourceSnapshots {",
      "occurrence_kind": "literal"
    },
    {
      "path": "crates/rdocx/src/comparison.rs",
      "line": 63424,
      "text": "let mut sources = SourceSnapshots {",
      "occurrence_kind": "literal"
    },
    {
      "path": "crates/rdocx/src/comparison.rs",
      "line": 65342,
      "text": "let mut sources = SourceSnapshots {",
      "occurrence_kind": "literal"
    },
    {
      "path": "crates/rdocx/src/comparison.rs",
      "line": 67757,
      "text": "let mut field_sources = SourceSnapshots {",
      "occurrence_kind": "literal"
    },
    {
      "path": "crates/rdocx/src/comparison.rs",
      "line": 76581,
      "text": ") -> super::SourceSnapshots {",
      "occurrence_kind": "declaration_or_method_header"
    },
    {
      "path": "crates/rdocx/src/comparison.rs",
      "line": 80323,
      "text": "let mut frame = SourceSnapshots {",
      "occurrence_kind": "literal"
    }
  ],
  "native_parser_coordinates_literals": [
    {
      "path": "crates/rdocx/src/comparison.rs",
      "line": 4850,
      "text": "coordinates = Some(NativeParserCoordinates {",
      "occurrence_kind": "literal"
    },
    {
      "path": "crates/rdocx/src/comparison.rs",
      "line": 10364,
      "text": "struct NativeParserCoordinates {",
      "occurrence_kind": "declaration_or_method_header"
    },
    {
      "path": "crates/rdocx/src/comparison.rs",
      "line": 10373,
      "text": "impl NativeParserCoordinates {",
      "occurrence_kind": "declaration_or_method_header"
    },
    {
      "path": "crates/rdocx/src/comparison.rs",
      "line": 10425,
      "text": "impl Clone for NativeParserCoordinates {",
      "occurrence_kind": "declaration_or_method_header"
    },
    {
      "path": "crates/rdocx/src/comparison.rs",
      "line": 19807,
      "text": "NativeParserCoordinates {",
      "occurrence_kind": "literal"
    },
    {
      "path": "crates/rdocx/src/comparison.rs",
      "line": 20191,
      "text": "NativeParserCoordinates {",
      "occurrence_kind": "literal"
    }
  ],
  "raw_pairing": {
    "actual_binding_calls": [
      11291,
      16523,
      16605,
      16614,
      16707,
      16801,
      19618,
      20543,
      21043
    ],
    "ordered_result_excluded": [
      11291,
      16614,
      19618
    ],
    "direct_Field_pairing_sites": [
      16523,
      16605,
      16707,
      16801,
      20543
    ],
    "final_complex_bookkeeping": 19591,
    "group_binding": 21043,
    "actual_group_raw_copy_and_binding": [
      22131,
      22136
    ],
    "unobserved_detached_raw_view": [
      29132,
      29213,
      29222
    ],
    "ordered_raw_splice_clears_producer": [
      30428,
      30446
    ],
    "actual_binding_struct_initializers": [
      3960,
      29222
    ],
    "proposed_pairing_points": 7,
    "scope": "site census only, no actual pairing/helper exists yet"
  },
  "native_helper_calls": {
    "story_document_with_input": [
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 1614,
        "domain": "production",
        "text": "story_document_with_input(original_body, &original_bindings)?;"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 1616,
        "domain": "production",
        "text": "story_document_with_input(edited_body, &edited_bindings)?;"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 3316,
        "domain": "production",
        "text": "story_document_with_input(original, original_bindings)?;"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 3317,
        "domain": "production",
        "text": "let (edited_document, edited_parser) = story_document_with_input(edited, edited_bindings)?;"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 3798,
        "domain": "production",
        "text": "Ok(story_document_with_input(inner, namespace_bindings)?.0)"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 10339,
        "domain": "production",
        "text": "let (main_document, main_parser) = story_document_with_input(parsed_body, &bindings)?;"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 16229,
        "domain": "production",
        "text": "let (model, parser_body) = story_document_with_input(inner_xml, &bindings)?;"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 16940,
        "domain": "production",
        "text": "story_document_with_input(&actual[inner.clone()], &bindings)?;"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 16968,
        "domain": "production",
        "text": "story_document_with_input(&source[root.clone()], &root_bindings)?;"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 17019,
        "domain": "production",
        "text": "story_document_with_input(&owner_xml[inner.clone()], &owner_bindings)?;"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 17039,
        "domain": "production",
        "text": "let (source_model, parser_body) = story_document_with_input(&xml[root.clone()], &bindings)?;"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 40805,
        "domain": "production",
        "text": "story_document_with_input(&left_content, &left_box.1)?;"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 40807,
        "domain": "production",
        "text": "story_document_with_input(&right_content, &right_box.1)?;"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 42117,
        "domain": "test",
        "text": "let (model, parser) = story_document_with_input(source, &bindings).unwrap();"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 42243,
        "domain": "test",
        "text": "story_document_with_input(source, &bindings).unwrap();"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 44102,
        "domain": "test",
        "text": "let (model, parser) = story_document_with_input(source, &bindings).unwrap();"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 44307,
        "domain": "test",
        "text": "let (model, parser) = story_document_with_input(inner, &bindings).unwrap();"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 44467,
        "domain": "test",
        "text": "let (model, parser) = story_document_with_input(source, &bindings).unwrap();"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 45015,
        "domain": "test",
        "text": "story_document_with_input(&body, &bindings).expect(\"Q1542 actual ordinary read\");"
      }
    ],
    "story_document_model_only": [
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 1118,
        "domain": "production",
        "text": "let left_model = story_document(left, left_bindings)?;"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 1119,
        "domain": "production",
        "text": "let right_model = story_document(right, right_bindings)?;"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 36204,
        "domain": "production",
        "text": "let model = story_document(&root, &Vec::new())?;"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 53356,
        "domain": "test",
        "text": "let parsed = story_document(&closed[content], &context).unwrap();"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 53579,
        "domain": "test",
        "text": "let model = story_document(body, &bindings).unwrap();"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 54678,
        "domain": "test",
        "text": "let model = super::story_document(body, &bindings).unwrap();"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 55023,
        "domain": "test",
        "text": "let mut model = super::story_document(body, &bindings).unwrap();"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 55811,
        "domain": "test",
        "text": "let typed = story_document(&raw[root], &bindings).unwrap();"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 56389,
        "domain": "test",
        "text": "let model = story_document(inner, &bindings)?;"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 56586,
        "domain": "test",
        "text": "let mut expected = story_document(&expected_source, &bindings).unwrap();"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 57002,
        "domain": "test",
        "text": "let am = story_document(ax, &ab).unwrap();"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 57003,
        "domain": "test",
        "text": "let bm = story_document(bx, &bb).unwrap();"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 57823,
        "domain": "test",
        "text": "let model0 = story_document(body0, &bindings0).unwrap();"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 57824,
        "domain": "test",
        "text": "let model1 = story_document(body1, &bindings1).unwrap();"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 58708,
        "domain": "test",
        "text": "let model = story_document(body, &bindings).unwrap();"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 58752,
        "domain": "test",
        "text": "let model = story_document(source, &bindings).unwrap();"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 58783,
        "domain": "test",
        "text": "let model = story_document(&source, &bindings).unwrap();"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 59010,
        "domain": "test",
        "text": "let document = story_document("
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 59316,
        "domain": "test",
        "text": "story_document("
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 61324,
        "domain": "test",
        "text": "let model = story_document(&body, &bindings).unwrap();"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 61382,
        "domain": "test",
        "text": "let model = story_document(inner, &bindings).unwrap();"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 61393,
        "domain": "test",
        "text": "let model = story_document(&changed, &bindings).unwrap();"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 61913,
        "domain": "test",
        "text": "let model = story_document(body, &bindings)?;"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 65297,
        "domain": "test",
        "text": "story_document(&content, &bindings).unwrap(),"
      }
    ],
    "story_wrapper": [
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 3355,
        "domain": "production",
        "text": "let (wrapped, offset) = story_wrapper(xml, bindings)?;"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 3805,
        "domain": "production",
        "text": "let (xml, offset) = story_wrapper(inner, namespace_bindings)?;"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 3842,
        "domain": "production",
        "text": "let (xml, offset) = story_wrapper(inner, bindings)?;"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 14802,
        "domain": "production",
        "text": "let (wrapped, offset) = story_wrapper(&occurrence.source, parent_scope)?;"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 21296,
        "domain": "production",
        "text": "let (wrapped, offset) = story_wrapper(&output, parent)?;"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 21457,
        "domain": "production",
        "text": "story_wrapper(xml, bindings)"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 22464,
        "domain": "production",
        "text": "let (wrapped, offset) = story_wrapper(xml, bindings)?;"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 30737,
        "domain": "production",
        "text": "let (wrapped, offset) = story_wrapper(xml, parent)?;"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 31444,
        "domain": "production",
        "text": "let (wrapped, offset) = story_wrapper(published, destination_parent)?;"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 40450,
        "domain": "production",
        "text": "let (wrapped, offset) = story_wrapper(&inner, &[])?;"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 40987,
        "domain": "production",
        "text": "let (wrapped, wrapper_offset) = story_wrapper(&tracked, &left_box.1)?;"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 40994,
        "domain": "production",
        "text": "let (input, _) = story_wrapper(&left_xml[left_inner.clone()], &left_box.1)?;"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 45745,
        "domain": "test",
        "text": "let (wrapped, _) = story_wrapper(&occurrence.source, &parent_scope).unwrap();"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 49150,
        "domain": "test",
        "text": "let (wrapped, offset) = story_wrapper(&tracked, &lc).unwrap();"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 49577,
        "domain": "test",
        "text": "let (wrapped, body_offset) = story_wrapper(&tracked, &lc).unwrap();"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 49882,
        "domain": "test",
        "text": "let (wrapped, _) = story_wrapper(&output, &destination).unwrap();"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 50081,
        "domain": "test",
        "text": "let (wrapped, body_offset) = story_wrapper(&tracked, &lc).unwrap();"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 50632,
        "domain": "test",
        "text": "let (base_bytes, _) = story_wrapper(&body[spans[0].clone()], &bindings).unwrap();"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 50761,
        "domain": "test",
        "text": "let (wrapped, _) = story_wrapper(&restored, &bindings).unwrap();"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 57013,
        "domain": "test",
        "text": "let (wrapped, offset) = story_wrapper(xml, bindings).unwrap();"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 61833,
        "domain": "test",
        "text": "story_wrapper(body, &bindings)"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 61837,
        "domain": "test",
        "text": "story_wrapper(body, &bindings)"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 75440,
        "domain": "test",
        "text": "let (source, _) = story_wrapper(&opaque, &[(\"xmlns:w\".into(), W_NS.into())]).unwrap();"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 75447,
        "domain": "test",
        "text": "let (source, _) = story_wrapper(opaque_inline, &[(\"xmlns:w\".into(), W_NS.into())]).unwrap();"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 75468,
        "domain": "test",
        "text": "let (source, _) = story_wrapper(owner, &[(\"xmlns:w\".into(), W_NS.into())]).unwrap();"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 75903,
        "domain": "test",
        "text": "let (wrapped, _) = story_wrapper(&sources[side], &[]).unwrap();"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 76603,
        "domain": "test",
        "text": "let (wrapped, _) = story_wrapper(source, &bindings).unwrap();"
      }
    ],
    "CT_Document_from_xml": [
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 1684,
        "domain": "production",
        "text": "let tracked = CT_Document::from_xml(&tracked_xml)?;"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 2515,
        "domain": "production",
        "text": "crate::document::DocumentModel::unproved(CT_Document::from_xml(&updated)?);"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 3808,
        "domain": "production",
        "text": "let model = CT_Document::from_xml(&xml)?;"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 3942,
        "domain": "production",
        "text": "candidate.document = crate::document::DocumentModel::unproved(CT_Document::from_xml(source)?);"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 48565,
        "domain": "test",
        "text": "let document = CT_Document::from_xml(document_xml.as_bytes()).unwrap();"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 48769,
        "domain": "test",
        "text": "let mut document = CT_Document::from_xml(xml.as_bytes()).unwrap();"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 48945,
        "domain": "test",
        "text": "let original = CT_Document::from_xml(left_xml.as_bytes()).unwrap();"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 48946,
        "domain": "test",
        "text": "let edited = CT_Document::from_xml(right_xml.as_bytes()).unwrap();"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 49382,
        "domain": "test",
        "text": "let original = CT_Document::from_xml(left_xml.as_bytes()).unwrap();"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 49383,
        "domain": "test",
        "text": "let edited = CT_Document::from_xml(right_xml.as_bytes()).unwrap();"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 49883,
        "domain": "test",
        "text": "CT_Document::from_xml(&wrapped).unwrap();"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 49937,
        "domain": "test",
        "text": "let original = CT_Document::from_xml(left_xml.as_bytes()).unwrap();"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 49938,
        "domain": "test",
        "text": "let edited = CT_Document::from_xml(right_xml.as_bytes()).unwrap();"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 50516,
        "domain": "test",
        "text": "let mut document = CT_Document::from_xml(xml.as_bytes()).unwrap();"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 50633,
        "domain": "test",
        "text": "let base = CT_Document::from_xml(&base_bytes).unwrap();"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 50762,
        "domain": "test",
        "text": "let reopened_document = CT_Document::from_xml(wrapped.as_slice()).unwrap();"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 59033,
        "domain": "test",
        "text": "rdocx_oxml::document::CT_Document::from_xml(format!("
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 61835,
        "domain": "test",
        "text": ".and_then(|xml| CT_Document::from_xml(&xml).map_err(Into::into))"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 61838,
        "domain": "test",
        "text": ".and_then(|(xml, _)| CT_Document::from_xml(&xml).map_err(Into::into))"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 66483,
        "domain": "test",
        "text": "let document = rdocx_oxml::document::CT_Document::from_xml(source.as_bytes()).unwrap();"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 80423,
        "domain": "test",
        "text": "let document = CT_Document::from_xml(original_xml.as_bytes()).unwrap();"
      }
    ],
    "lower_initial_factory_callers": [
      {
        "path": "crates/rdocx-oxml/src/comments.rs",
        "line": 309,
        "callee": "CT_P::from_xml_initial_with_read_output"
      },
      {
        "path": "crates/rdocx-oxml/src/document.rs",
        "line": 14934,
        "callee": "CT_P::from_xml_initial_with_read_output"
      },
      {
        "path": "crates/rdocx-oxml/src/document.rs",
        "line": 15042,
        "callee": "CT_Sdt::from_raw_initial_with_mapped_context_and_maps"
      },
      {
        "path": "crates/rdocx-oxml/src/footnotes.rs",
        "line": 320,
        "callee": "CT_P::from_xml_initial_with_read_output"
      },
      {
        "path": "crates/rdocx-oxml/src/header_footer.rs",
        "line": 276,
        "callee": "CT_P::from_xml_initial_with_read_output"
      },
      {
        "path": "crates/rdocx-oxml/src/table.rs",
        "line": 3780,
        "callee": "CT_P::from_xml_initial_with_read_output"
      },
      {
        "path": "crates/rdocx-oxml/src/table.rs",
        "line": 3886,
        "callee": "CT_Sdt::from_raw_initial_with_mapped_context_and_maps"
      },
      {
        "path": "crates/rdocx-oxml/src/table.rs",
        "line": 4411,
        "callee": "CT_Sdt::from_raw_initial_with_mapped_context_and_maps"
      },
      {
        "path": "crates/rdocx-oxml/src/table.rs",
        "line": 5062,
        "callee": "CT_Sdt::from_raw_initial_with_mapped_context_and_maps"
      }
    ],
    "scope": "complete textual named-call census, not semantic completion of all dispositions",
    "story_input_production_calls": 13,
    "story_input_test_calls": 6
  },
  "rules": [
    "All actual named and Self builders migrate. Declaration matches are retained in occurrence lists and explicitly are not extra initializers.",
    "Preserve ordinary None, inherit only same actual observer; no account selection from cursor or observation.",
    "Exact source file names and line citations bind frozen source only. Current F405 provider uses corresponding same substantive core at its own source lines."
  ],
  "counts": {
    "WordParagraphReadOutput_literal_or_destructure": 17,
    "FieldProducerRead_literal": 14,
    "ControlSourceCursor_named_literal": 3,
    "ControlSourceCursor_self_builder": 2,
    "SourceSnapshots_named_literal": 34,
    "NativeParserCoordinates_named_literal": 3,
    "NativeParserCoordinates_self_builder": 2
  },
  "hld_impact": [
    "docs/hld/03-architecture.md",
    "docs/hld/04-opc-and-packaging.md",
    "docs/hld/10-bindings-spec.md",
    "docs/hld/12-testing-strategy.md",
    "docs/hld/14-development-backlog.md"
  ],
  "source_mutation_sites": {
    "text.rs": [
      10690,
      12211,
      16922,
      19591,
      22124,
      29160,
      30428
    ],
    "rule": "Existing substantive Arc::make_mut source sites retained unchanged. A Weak-only make_mut may move allocation, but adds no raw Vec clone when strong_count was one. Strong-count COW already clones on the old path. Count retained owner footprint; no exact allocator or RSS claim."
  }
}
```


### Incorporated exact retained-input schema or epoch census, Q1747-Q1748-CENSUS1.json

```json
{
  "status": "prospective narrow safe timing/work amendment, not code",
  "original_census": {
    "status": "proposed complete migration census, not implementation or runtime",
    "frozen_source": "43d8dc8d0d2c4b30e33f8f8a42f30511a22b5b6c80cad47c3be9e31ac70e0ef3",
    "transport_occurrences": {
      "WordParagraphReadOutput": [
        {
          "path": "crates/rdocx-oxml/src/placeholder.rs",
          "line": 3012,
          "text": "crate::text::WordParagraphReadOutput {"
        },
        {
          "path": "crates/rdocx-oxml/src/footnotes.rs",
          "line": 325,
          "text": "crate::text::WordParagraphReadOutput {"
        },
        {
          "path": "crates/rdocx-oxml/src/comments.rs",
          "line": 314,
          "text": "crate::text::WordParagraphReadOutput {"
        },
        {
          "path": "crates/rdocx-oxml/src/table.rs",
          "line": 3760,
          "text": "let output = crate::text::WordParagraphReadOutput {"
        },
        {
          "path": "crates/rdocx-oxml/src/document.rs",
          "line": 14914,
          "text": "let output = crate::text::WordParagraphReadOutput {"
        },
        {
          "path": "crates/rdocx-oxml/src/text.rs",
          "line": 17628,
          "text": "WordParagraphReadOutput {"
        },
        {
          "path": "crates/rdocx-oxml/src/text.rs",
          "line": 17639,
          "text": "WordParagraphReadOutput {"
        },
        {
          "path": "crates/rdocx-oxml/src/text.rs",
          "line": 22739,
          "text": "WordParagraphReadOutput {"
        },
        {
          "path": "crates/rdocx-oxml/src/text.rs",
          "line": 26570,
          "text": "WordParagraphReadOutput {"
        },
        {
          "path": "crates/rdocx-oxml/src/text.rs",
          "line": 26640,
          "text": "WordParagraphReadOutput {"
        },
        {
          "path": "crates/rdocx-oxml/src/text.rs",
          "line": 26794,
          "text": "WordParagraphReadOutput {"
        },
        {
          "path": "crates/rdocx-oxml/src/text.rs",
          "line": 26849,
          "text": "let WordParagraphReadOutput {"
        },
        {
          "path": "crates/rdocx-oxml/src/text.rs",
          "line": 26875,
          "text": "WordParagraphReadOutput {"
        },
        {
          "path": "crates/rdocx-oxml/src/text.rs",
          "line": 26895,
          "text": "let WordParagraphReadOutput {"
        },
        {
          "path": "crates/rdocx-oxml/src/revision.rs",
          "line": 2462,
          "text": "crate::text::WordParagraphReadOutput {"
        },
        {
          "path": "crates/rdocx-oxml/src/revision.rs",
          "line": 2527,
          "text": "crate::text::WordParagraphReadOutput {"
        },
        {
          "path": "crates/rdocx-oxml/src/content_control.rs",
          "line": 3386,
          "text": "crate::text::WordParagraphReadOutput {"
        }
      ],
      "FieldProducerRead": [
        {
          "path": "crates/rdocx-oxml/src/text.rs",
          "line": 4565,
          "text": "FieldProducerRead {"
        },
        {
          "path": "crates/rdocx-oxml/src/text.rs",
          "line": 4686,
          "text": "FieldProducerRead {"
        },
        {
          "path": "crates/rdocx-oxml/src/text.rs",
          "line": 4785,
          "text": "FieldProducerRead {"
        },
        {
          "path": "crates/rdocx-oxml/src/text.rs",
          "line": 11207,
          "text": "constructor.as_mut().map(|constructor| FieldProducerRead {"
        },
        {
          "path": "crates/rdocx-oxml/src/text.rs",
          "line": 11241,
          "text": "constructor.as_mut().map(|constructor| FieldProducerRead {"
        },
        {
          "path": "crates/rdocx-oxml/src/text.rs",
          "line": 11269,
          "text": "let mut context = FieldProducerRead {"
        },
        {
          "path": "crates/rdocx-oxml/src/text.rs",
          "line": 26857,
          "text": "let producer = Some(FieldProducerRead {"
        },
        {
          "path": "crates/rdocx-oxml/src/text.rs",
          "line": 40389,
          "text": "Some(FieldProducerRead {"
        },
        {
          "path": "crates/rdocx-oxml/src/text.rs",
          "line": 42113,
          "text": "let read = FieldProducerRead {"
        },
        {
          "path": "crates/rdocx-oxml/src/revision.rs",
          "line": 1526,
          "text": ".map(|constructor| crate::text::FieldProducerRead {"
        },
        {
          "path": "crates/rdocx-oxml/src/revision.rs",
          "line": 1545,
          "text": "crate::text::FieldProducerRead {"
        },
        {
          "path": "crates/rdocx-oxml/src/revision.rs",
          "line": 1574,
          "text": ".map(|constructor| crate::text::FieldProducerRead {"
        },
        {
          "path": "crates/rdocx-oxml/src/revision.rs",
          "line": 1615,
          "text": ".map(|constructor| crate::text::FieldProducerRead {"
        },
        {
          "path": "crates/rdocx-oxml/src/content_control.rs",
          "line": 2550,
          "text": "crate::text::FieldProducerRead {"
        }
      ],
      "ControlSourceCursor": [
        {
          "path": "crates/rdocx-oxml/src/document.rs",
          "line": 3397,
          "text": "Ok(ControlSourceCursor {"
        },
        {
          "path": "crates/rdocx-oxml/src/document.rs",
          "line": 3670,
          "text": "ControlSourceCursor {"
        },
        {
          "path": "crates/rdocx-oxml/src/document.rs",
          "line": 3783,
          "text": "ControlSourceCursor {"
        }
      ]
    },
    "fixed_sites": {
      "cursor_self_builders": [
        3440,
        3747
      ],
      "cursor_bind_capture_callers": {
        "content_control.rs": [
          2618
        ],
        "text.rs": [
          26559
        ],
        "placeholder.rs": [
          2995
        ]
      },
      "producer_inherit": {
        "text.rs": [
          4565,
          4686,
          4785,
          26857
        ],
        "content_control.rs": [
          2550
        ]
      },
      "producer_none": {
        "text.rs": [
          11207,
          11241,
          11269,
          40389,
          42113
        ],
        "revision.rs": [
          1526,
          1545,
          1574,
          1615
        ]
      },
      "initial_factories": {
        "document.rs": [
          14934,
          15042
        ],
        "table.rs": [
          3780,
          3886,
          4411,
          5062
        ],
        "comments.rs": [
          309
        ],
        "footnotes.rs": [
          320
        ],
        "header_footer.rs": [
          276
        ]
      },
      "initial_control_preparation_tuple": {
        "document.rs": [
          15042
        ],
        "table.rs": [
          3886,
          4411,
          5062
        ]
      },
      "core_callers_document": [
        7805,
        15425
      ],
      "admitted_wrapper_callers_document": [
        8840,
        15413
      ],
      "paragraph_output_move": [
        26849,
        26875,
        26895
      ],
      "paragraph_output_explicit_none": [
        26794
      ],
      "parser_coordinates_self_builders": [
        10376,
        10425
      ],
      "document_model": {
        "definition": 9343,
        "clone": 9352,
        "unproved": 9365,
        "opening_pair": 9372,
        "into_inner": 9388,
        "deref_mut": 9401,
        "eq": 9408,
        "debug": 9415,
        "default": 9421,
        "opening_pair_callers": [
          32434,
          104809,
          104810
        ],
        "part_lookup": 32070,
        "same_old_reader": 32128
      },
      "native_work_explicit_tls_initializer": 214
    },
    "native_source_snapshots_literals": [
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 16487,
        "text": "let mut snapshots = SourceSnapshots {",
        "occurrence_kind": "literal"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 17186,
        "text": "let mut snapshots = SourceSnapshots {",
        "occurrence_kind": "literal"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 18066,
        "text": "struct SourceSnapshots {",
        "occurrence_kind": "declaration_or_method_header"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 18112,
        "text": "impl SourceSnapshots {",
        "occurrence_kind": "declaration_or_method_header"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 19373,
        "text": "let mut frame = SourceSnapshots {",
        "occurrence_kind": "literal"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 21392,
        "text": "let mut frame = SourceSnapshots {",
        "occurrence_kind": "literal"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 36749,
        "text": "let mut result_sources = SourceSnapshots {",
        "occurrence_kind": "literal"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 42118,
        "text": "let mut frame = SourceSnapshots {",
        "occurrence_kind": "literal"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 42344,
        "text": "fn f387_q1682_capture(document: &Document, role: usize, story: &str) -> super::SourceSnapshots {",
        "occurrence_kind": "declaration_or_method_header"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 42349,
        "text": "let mut snapshots = SourceSnapshots {",
        "occurrence_kind": "literal"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 43377,
        "text": "let mut snapshots = SourceSnapshots {",
        "occurrence_kind": "literal"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 44103,
        "text": "let mut frame = SourceSnapshots {",
        "occurrence_kind": "literal"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 44308,
        "text": "let mut frame = SourceSnapshots {",
        "occurrence_kind": "literal"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 44471,
        "text": "let mut frame = SourceSnapshots {",
        "occurrence_kind": "literal"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 44582,
        "text": "let mut inactive = SourceSnapshots {",
        "occurrence_kind": "literal"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 45018,
        "text": "let mut sources = SourceSnapshots {",
        "occurrence_kind": "literal"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 45286,
        "text": "let mut sources = SourceSnapshots {",
        "occurrence_kind": "literal"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 45426,
        "text": "let mut sources = SourceSnapshots {",
        "occurrence_kind": "literal"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 45633,
        "text": "let mut snapshots = SourceSnapshots {",
        "occurrence_kind": "literal"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 45691,
        "text": "let mut snapshots = SourceSnapshots {",
        "occurrence_kind": "literal"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 45897,
        "text": "let mut sources = SourceSnapshots {",
        "occurrence_kind": "literal"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 45924,
        "text": "SourceSnapshots {",
        "occurrence_kind": "literal"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 45929,
        "text": "SourceSnapshots {",
        "occurrence_kind": "literal"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 49075,
        "text": "let mut source = SourceSnapshots {",
        "occurrence_kind": "literal"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 49507,
        "text": "let mut checked_sources = SourceSnapshots {",
        "occurrence_kind": "literal"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 50028,
        "text": "let mut checked_sources = SourceSnapshots {",
        "occurrence_kind": "literal"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 54680,
        "text": "let mut snapshots = super::SourceSnapshots {",
        "occurrence_kind": "literal"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 54906,
        "text": "let mut snapshots = super::SourceSnapshots {",
        "occurrence_kind": "literal"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 54973,
        "text": "let mut snapshots = super::SourceSnapshots {",
        "occurrence_kind": "literal"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 55025,
        "text": "let mut snapshots = super::SourceSnapshots {",
        "occurrence_kind": "literal"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 57053,
        "text": "let mut frame = SourceSnapshots {",
        "occurrence_kind": "literal"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 57825,
        "text": "let mut frame = SourceSnapshots {",
        "occurrence_kind": "literal"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 58565,
        "text": "let mut snapshots = SourceSnapshots {",
        "occurrence_kind": "literal"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 63424,
        "text": "let mut sources = SourceSnapshots {",
        "occurrence_kind": "literal"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 65342,
        "text": "let mut sources = SourceSnapshots {",
        "occurrence_kind": "literal"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 67757,
        "text": "let mut field_sources = SourceSnapshots {",
        "occurrence_kind": "literal"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 76581,
        "text": ") -> super::SourceSnapshots {",
        "occurrence_kind": "declaration_or_method_header"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 80323,
        "text": "let mut frame = SourceSnapshots {",
        "occurrence_kind": "literal"
      }
    ],
    "native_parser_coordinates_literals": [
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 4850,
        "text": "coordinates = Some(NativeParserCoordinates {",
        "occurrence_kind": "literal"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 10364,
        "text": "struct NativeParserCoordinates {",
        "occurrence_kind": "declaration_or_method_header"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 10373,
        "text": "impl NativeParserCoordinates {",
        "occurrence_kind": "declaration_or_method_header"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 10425,
        "text": "impl Clone for NativeParserCoordinates {",
        "occurrence_kind": "declaration_or_method_header"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 19807,
        "text": "NativeParserCoordinates {",
        "occurrence_kind": "literal"
      },
      {
        "path": "crates/rdocx/src/comparison.rs",
        "line": 20191,
        "text": "NativeParserCoordinates {",
        "occurrence_kind": "literal"
      }
    ],
    "raw_pairing": {
      "actual_binding_calls": [
        11291,
        16523,
        16605,
        16614,
        16707,
        16801,
        19618,
        20543,
        21043
      ],
      "ordered_result_excluded": [
        11291,
        16614,
        19618
      ],
      "direct_Field_pairing_sites": [
        16523,
        16605,
        16707,
        16801,
        20543
      ],
      "final_complex_bookkeeping": 19591,
      "group_binding": 21043,
      "actual_group_raw_copy_and_binding": [
        22131,
        22136
      ],
      "unobserved_detached_raw_view": [
        29132,
        29213,
        29222
      ],
      "ordered_raw_splice_clears_producer": [
        30428,
        30446
      ],
      "actual_binding_struct_initializers": [
        3960,
        29222
      ],
      "proposed_pairing_points": 7,
      "scope": "site census only, no actual pairing/helper exists yet"
    },
    "native_helper_calls": {
      "story_document_with_input": [
        {
          "path": "crates/rdocx/src/comparison.rs",
          "line": 1614,
          "domain": "production",
          "text": "story_document_with_input(original_body, &original_bindings)?;"
        },
        {
          "path": "crates/rdocx/src/comparison.rs",
          "line": 1616,
          "domain": "production",
          "text": "story_document_with_input(edited_body, &edited_bindings)?;"
        },
        {
          "path": "crates/rdocx/src/comparison.rs",
          "line": 3316,
          "domain": "production",
          "text": "story_document_with_input(original, original_bindings)?;"
        },
        {
          "path": "crates/rdocx/src/comparison.rs",
          "line": 3317,
          "domain": "production",
          "text": "let (edited_document, edited_parser) = story_document_with_input(edited, edited_bindings)?;"
        },
        {
          "path": "crates/rdocx/src/comparison.rs",
          "line": 3798,
          "domain": "production",
          "text": "Ok(story_document_with_input(inner, namespace_bindings)?.0)"
        },
        {
          "path": "crates/rdocx/src/comparison.rs",
          "line": 10339,
          "domain": "production",
          "text": "let (main_document, main_parser) = story_document_with_input(parsed_body, &bindings)?;"
        },
        {
          "path": "crates/rdocx/src/comparison.rs",
          "line": 16229,
          "domain": "production",
          "text": "let (model, parser_body) = story_document_with_input(inner_xml, &bindings)?;"
        },
        {
          "path": "crates/rdocx/src/comparison.rs",
          "line": 16940,
          "domain": "production",
          "text": "story_document_with_input(&actual[inner.clone()], &bindings)?;"
        },
        {
          "path": "crates/rdocx/src/comparison.rs",
          "line": 16968,
          "domain": "production",
          "text": "story_document_with_input(&source[root.clone()], &root_bindings)?;"
        },
        {
          "path": "crates/rdocx/src/comparison.rs",
          "line": 17019,
          "domain": "production",
          "text": "story_document_with_input(&owner_xml[inner.clone()], &owner_bindings)?;"
        },
        {
          "path": "crates/rdocx/src/comparison.rs",
          "line": 17039,
          "domain": "production",
          "text": "let (source_model, parser_body) = story_document_with_input(&xml[root.clone()], &bindings)?;"
        },
        {
          "path": "crates/rdocx/src/comparison.rs",
          "line": 40805,
          "domain": "production",
          "text": "story_document_with_input(&left_content, &left_box.1)?;"
        },
        {
          "path": "crates/rdocx/src/comparison.rs",
          "line": 40807,
          "domain": "production",
          "text": "story_document_with_input(&right_content, &right_box.1)?;"
        },
        {
          "path": "crates/rdocx/src/comparison.rs",
          "line": 42117,
          "domain": "test",
          "text": "let (model, parser) = story_document_with_input(source, &bindings).unwrap();"
        },
        {
          "path": "crates/rdocx/src/comparison.rs",
          "line": 42243,
          "domain": "test",
          "text": "story_document_with_input(source, &bindings).unwrap();"
        },
        {
          "path": "crates/rdocx/src/comparison.rs",
          "line": 44102,
          "domain": "test",
          "text": "let (model, parser) = story_document_with_input(source, &bindings).unwrap();"
        },
        {
          "path": "crates/rdocx/src/comparison.rs",
          "line": 44307,
          "domain": "test",
          "text": "let (model, parser) = story_document_with_input(inner, &bindings).unwrap();"
        },
        {
          "path": "crates/rdocx/src/comparison.rs",
          "line": 44467,
          "domain": "test",
          "text": "let (model, parser) = story_document_with_input(source, &bindings).unwrap();"
        },
        {
          "path": "crates/rdocx/src/comparison.rs",
          "line": 45015,
          "domain": "test",
          "text": "story_document_with_input(&body, &bindings).expect(\"Q1542 actual ordinary read\");"
        }
      ],
      "story_document_model_only": [
        {
          "path": "crates/rdocx/src/comparison.rs",
          "line": 1118,
          "domain": "production",
          "text": "let left_model = story_document(left, left_bindings)?;"
        },
        {
          "path": "crates/rdocx/src/comparison.rs",
          "line": 1119,
          "domain": "production",
          "text": "let right_model = story_document(right, right_bindings)?;"
        },
        {
          "path": "crates/rdocx/src/comparison.rs",
          "line": 36204,
          "domain": "production",
          "text": "let model = story_document(&root, &Vec::new())?;"
        },
        {
          "path": "crates/rdocx/src/comparison.rs",
          "line": 53356,
          "domain": "test",
          "text": "let parsed = story_document(&closed[content], &context).unwrap();"
        },
        {
          "path": "crates/rdocx/src/comparison.rs",
          "line": 53579,
          "domain": "test",
          "text": "let model = story_document(body, &bindings).unwrap();"
        },
        {
          "path": "crates/rdocx/src/comparison.rs",
          "line": 54678,
          "domain": "test",
          "text": "let model = super::story_document(body, &bindings).unwrap();"
        },
        {
          "path": "crates/rdocx/src/comparison.rs",
          "line": 55023,
          "domain": "test",
          "text": "let mut model = super::story_document(body, &bindings).unwrap();"
        },
        {
          "path": "crates/rdocx/src/comparison.rs",
          "line": 55811,
          "domain": "test",
          "text": "let typed = story_document(&raw[root], &bindings).unwrap();"
        },
        {
          "path": "crates/rdocx/src/comparison.rs",
          "line": 56389,
          "domain": "test",
          "text": "let model = story_document(inner, &bindings)?;"
        },
        {
          "path": "crates/rdocx/src/comparison.rs",
          "line": 56586,
          "domain": "test",
          "text": "let mut expected = story_document(&expected_source, &bindings).unwrap();"
        },
        {
          "path": "crates/rdocx/src/comparison.rs",
          "line": 57002,
          "domain": "test",
          "text": "let am = story_document(ax, &ab).unwrap();"
        },
        {
          "path": "crates/rdocx/src/comparison.rs",
          "line": 57003,
          "domain": "test",
          "text": "let bm = story_document(bx, &bb).unwrap();"
        },
        {
          "path": "crates/rdocx/src/comparison.rs",
          "line": 57823,
          "domain": "test",
          "text": "let model0 = story_document(body0, &bindings0).unwrap();"
        },
        {
          "path": "crates/rdocx/src/comparison.rs",
          "line": 57824,
          "domain": "test",
          "text": "let model1 = story_document(body1, &bindings1).unwrap();"
        },
        {
          "path": "crates/rdocx/src/comparison.rs",
          "line": 58708,
          "domain": "test",
          "text": "let model = story_document(body, &bindings).unwrap();"
        },
        {
          "path": "crates/rdocx/src/comparison.rs",
          "line": 58752,
          "domain": "test",
          "text": "let model = story_document(source, &bindings).unwrap();"
        },
        {
          "path": "crates/rdocx/src/comparison.rs",
          "line": 58783,
          "domain": "test",
          "text": "let model = story_document(&source, &bindings).unwrap();"
        },
        {
          "path": "crates/rdocx/src/comparison.rs",
          "line": 59010,
          "domain": "test",
          "text": "let document = story_document("
        },
        {
          "path": "crates/rdocx/src/comparison.rs",
          "line": 59316,
          "domain": "test",
          "text": "story_document("
        },
        {
          "path": "crates/rdocx/src/comparison.rs",
          "line": 61324,
          "domain": "test",
          "text": "let model = story_document(&body, &bindings).unwrap();"
        },
        {
          "path": "crates/rdocx/src/comparison.rs",
          "line": 61382,
          "domain": "test",
          "text": "let model = story_document(inner, &bindings).unwrap();"
        },
        {
          "path": "crates/rdocx/src/comparison.rs",
          "line": 61393,
          "domain": "test",
          "text": "let model = story_document(&changed, &bindings).unwrap();"
        },
        {
          "path": "crates/rdocx/src/comparison.rs",
          "line": 61913,
          "domain": "test",
          "text": "let model = story_document(body, &bindings)?;"
        },
        {
          "path": "crates/rdocx/src/comparison.rs",
          "line": 65297,
          "domain": "test",
          "text": "story_document(&content, &bindings).unwrap(),"
        }
      ],
      "story_wrapper": [
        {
          "path": "crates/rdocx/src/comparison.rs",
          "line": 3355,
          "domain": "production",
          "text": "let (wrapped, offset) = story_wrapper(xml, bindings)?;"
        },
        {
          "path": "crates/rdocx/src/comparison.rs",
          "line": 3805,
          "domain": "production",
          "text": "let (xml, offset) = story_wrapper(inner, namespace_bindings)?;"
        },
        {
          "path": "crates/rdocx/src/comparison.rs",
          "line": 3842,
          "domain": "production",
          "text": "let (xml, offset) = story_wrapper(inner, bindings)?;"
        },
        {
          "path": "crates/rdocx/src/comparison.rs",
          "line": 14802,
          "domain": "production",
          "text": "let (wrapped, offset) = story_wrapper(&occurrence.source, parent_scope)?;"
        },
        {
          "path": "crates/rdocx/src/comparison.rs",
          "line": 21296,
          "domain": "production",
          "text": "let (wrapped, offset) = story_wrapper(&output, parent)?;"
        },
        {
          "path": "crates/rdocx/src/comparison.rs",
          "line": 21457,
          "domain": "production",
          "text": "story_wrapper(xml, bindings)"
        },
        {
          "path": "crates/rdocx/src/comparison.rs",
          "line": 22464,
          "domain": "production",
          "text": "let (wrapped, offset) = story_wrapper(xml, bindings)?;"
        },
        {
          "path": "crates/rdocx/src/comparison.rs",
          "line": 30737,
          "domain": "production",
          "text": "let (wrapped, offset) = story_wrapper(xml, parent)?;"
        },
        {
          "path": "crates/rdocx/src/comparison.rs",
          "line": 31444,
          "domain": "production",
          "text": "let (wrapped, offset) = story_wrapper(published, destination_parent)?;"
        },
        {
          "path": "crates/rdocx/src/comparison.rs",
          "line": 40450,
          "domain": "production",
          "text": "let (wrapped, offset) = story_wrapper(&inner, &[])?;"
        },
        {
          "path": "crates/rdocx/src/comparison.rs",
          "line": 40987,
          "domain": "production",
          "text": "let (wrapped, wrapper_offset) = story_wrapper(&tracked, &left_box.1)?;"
        },
        {
          "path": "crates/rdocx/src/comparison.rs",
          "line": 40994,
          "domain": "production",
          "text": "let (input, _) = story_wrapper(&left_xml[left_inner.clone()], &left_box.1)?;"
        },
        {
          "path": "crates/rdocx/src/comparison.rs",
          "line": 45745,
          "domain": "test",
          "text": "let (wrapped, _) = story_wrapper(&occurrence.source, &parent_scope).unwrap();"
        },
        {
          "path": "crates/rdocx/src/comparison.rs",
          "line": 49150,
          "domain": "test",
          "text": "let (wrapped, offset) = story_wrapper(&tracked, &lc).unwrap();"
        },
        {
          "path": "crates/rdocx/src/comparison.rs",
          "line": 49577,
          "domain": "test",
          "text": "let (wrapped, body_offset) = story_wrapper(&tracked, &lc).unwrap();"
        },
        {
          "path": "crates/rdocx/src/comparison.rs",
          "line": 49882,
          "domain": "test",
          "text": "let (wrapped, _) = story_wrapper(&output, &destination).unwrap();"
        },
        {
          "path": "crates/rdocx/src/comparison.rs",
          "line": 50081,
          "domain": "test",
          "text": "let (wrapped, body_offset) = story_wrapper(&tracked, &lc).unwrap();"
        },
        {
          "path": "crates/rdocx/src/comparison.rs",
          "line": 50632,
          "domain": "test",
          "text": "let (base_bytes, _) = story_wrapper(&body[spans[0].clone()], &bindings).unwrap();"
        },
        {
          "path": "crates/rdocx/src/comparison.rs",
          "line": 50761,
          "domain": "test",
          "text": "let (wrapped, _) = story_wrapper(&restored, &bindings).unwrap();"
        },
        {
          "path": "crates/rdocx/src/comparison.rs",
          "line": 57013,
          "domain": "test",
          "text": "let (wrapped, offset) = story_wrapper(xml, bindings).unwrap();"
        },
        {
          "path": "crates/rdocx/src/comparison.rs",
          "line": 61833,
          "domain": "test",
          "text": "story_wrapper(body, &bindings)"
        },
        {
          "path": "crates/rdocx/src/comparison.rs",
          "line": 61837,
          "domain": "test",
          "text": "story_wrapper(body, &bindings)"
        },
        {
          "path": "crates/rdocx/src/comparison.rs",
          "line": 75440,
          "domain": "test",
          "text": "let (source, _) = story_wrapper(&opaque, &[(\"xmlns:w\".into(), W_NS.into())]).unwrap();"
        },
        {
          "path": "crates/rdocx/src/comparison.rs",
          "line": 75447,
          "domain": "test",
          "text": "let (source, _) = story_wrapper(opaque_inline, &[(\"xmlns:w\".into(), W_NS.into())]).unwrap();"
        },
        {
          "path": "crates/rdocx/src/comparison.rs",
          "line": 75468,
          "domain": "test",
          "text": "let (source, _) = story_wrapper(owner, &[(\"xmlns:w\".into(), W_NS.into())]).unwrap();"
        },
        {
          "path": "crates/rdocx/src/comparison.rs",
          "line": 75903,
          "domain": "test",
          "text": "let (wrapped, _) = story_wrapper(&sources[side], &[]).unwrap();"
        },
        {
          "path": "crates/rdocx/src/comparison.rs",
          "line": 76603,
          "domain": "test",
          "text": "let (wrapped, _) = story_wrapper(source, &bindings).unwrap();"
        }
      ],
      "CT_Document_from_xml": [
        {
          "path": "crates/rdocx/src/comparison.rs",
          "line": 1684,
          "domain": "production",
          "text": "let tracked = CT_Document::from_xml(&tracked_xml)?;"
        },
        {
          "path": "crates/rdocx/src/comparison.rs",
          "line": 2515,
          "domain": "production",
          "text": "crate::document::DocumentModel::unproved(CT_Document::from_xml(&updated)?);"
        },
        {
          "path": "crates/rdocx/src/comparison.rs",
          "line": 3808,
          "domain": "production",
          "text": "let model = CT_Document::from_xml(&xml)?;"
        },
        {
          "path": "crates/rdocx/src/comparison.rs",
          "line": 3942,
          "domain": "production",
          "text": "candidate.document = crate::document::DocumentModel::unproved(CT_Document::from_xml(source)?);"
        },
        {
          "path": "crates/rdocx/src/comparison.rs",
          "line": 48565,
          "domain": "test",
          "text": "let document = CT_Document::from_xml(document_xml.as_bytes()).unwrap();"
        },
        {
          "path": "crates/rdocx/src/comparison.rs",
          "line": 48769,
          "domain": "test",
          "text": "let mut document = CT_Document::from_xml(xml.as_bytes()).unwrap();"
        },
        {
          "path": "crates/rdocx/src/comparison.rs",
          "line": 48945,
          "domain": "test",
          "text": "let original = CT_Document::from_xml(left_xml.as_bytes()).unwrap();"
        },
        {
          "path": "crates/rdocx/src/comparison.rs",
          "line": 48946,
          "domain": "test",
          "text": "let edited = CT_Document::from_xml(right_xml.as_bytes()).unwrap();"
        },
        {
          "path": "crates/rdocx/src/comparison.rs",
          "line": 49382,
          "domain": "test",
          "text": "let original = CT_Document::from_xml(left_xml.as_bytes()).unwrap();"
        },
        {
          "path": "crates/rdocx/src/comparison.rs",
          "line": 49383,
          "domain": "test",
          "text": "let edited = CT_Document::from_xml(right_xml.as_bytes()).unwrap();"
        },
        {
          "path": "crates/rdocx/src/comparison.rs",
          "line": 49883,
          "domain": "test",
          "text": "CT_Document::from_xml(&wrapped).unwrap();"
        },
        {
          "path": "crates/rdocx/src/comparison.rs",
          "line": 49937,
          "domain": "test",
          "text": "let original = CT_Document::from_xml(left_xml.as_bytes()).unwrap();"
        },
        {
          "path": "crates/rdocx/src/comparison.rs",
          "line": 49938,
          "domain": "test",
          "text": "let edited = CT_Document::from_xml(right_xml.as_bytes()).unwrap();"
        },
        {
          "path": "crates/rdocx/src/comparison.rs",
          "line": 50516,
          "domain": "test",
          "text": "let mut document = CT_Document::from_xml(xml.as_bytes()).unwrap();"
        },
        {
          "path": "crates/rdocx/src/comparison.rs",
          "line": 50633,
          "domain": "test",
          "text": "let base = CT_Document::from_xml(&base_bytes).unwrap();"
        },
        {
          "path": "crates/rdocx/src/comparison.rs",
          "line": 50762,
          "domain": "test",
          "text": "let reopened_document = CT_Document::from_xml(wrapped.as_slice()).unwrap();"
        },
        {
          "path": "crates/rdocx/src/comparison.rs",
          "line": 59033,
          "domain": "test",
          "text": "rdocx_oxml::document::CT_Document::from_xml(format!("
        },
        {
          "path": "crates/rdocx/src/comparison.rs",
          "line": 61835,
          "domain": "test",
          "text": ".and_then(|xml| CT_Document::from_xml(&xml).map_err(Into::into))"
        },
        {
          "path": "crates/rdocx/src/comparison.rs",
          "line": 61838,
          "domain": "test",
          "text": ".and_then(|(xml, _)| CT_Document::from_xml(&xml).map_err(Into::into))"
        },
        {
          "path": "crates/rdocx/src/comparison.rs",
          "line": 66483,
          "domain": "test",
          "text": "let document = rdocx_oxml::document::CT_Document::from_xml(source.as_bytes()).unwrap();"
        },
        {
          "path": "crates/rdocx/src/comparison.rs",
          "line": 80423,
          "domain": "test",
          "text": "let document = CT_Document::from_xml(original_xml.as_bytes()).unwrap();"
        }
      ],
      "lower_initial_factory_callers": [
        {
          "path": "crates/rdocx-oxml/src/comments.rs",
          "line": 309,
          "callee": "CT_P::from_xml_initial_with_read_output"
        },
        {
          "path": "crates/rdocx-oxml/src/document.rs",
          "line": 14934,
          "callee": "CT_P::from_xml_initial_with_read_output"
        },
        {
          "path": "crates/rdocx-oxml/src/document.rs",
          "line": 15042,
          "callee": "CT_Sdt::from_raw_initial_with_mapped_context_and_maps"
        },
        {
          "path": "crates/rdocx-oxml/src/footnotes.rs",
          "line": 320,
          "callee": "CT_P::from_xml_initial_with_read_output"
        },
        {
          "path": "crates/rdocx-oxml/src/header_footer.rs",
          "line": 276,
          "callee": "CT_P::from_xml_initial_with_read_output"
        },
        {
          "path": "crates/rdocx-oxml/src/table.rs",
          "line": 3780,
          "callee": "CT_P::from_xml_initial_with_read_output"
        },
        {
          "path": "crates/rdocx-oxml/src/table.rs",
          "line": 3886,
          "callee": "CT_Sdt::from_raw_initial_with_mapped_context_and_maps"
        },
        {
          "path": "crates/rdocx-oxml/src/table.rs",
          "line": 4411,
          "callee": "CT_Sdt::from_raw_initial_with_mapped_context_and_maps"
        },
        {
          "path": "crates/rdocx-oxml/src/table.rs",
          "line": 5062,
          "callee": "CT_Sdt::from_raw_initial_with_mapped_context_and_maps"
        }
      ],
      "scope": "complete textual named-call census, not semantic completion of all dispositions",
      "story_input_production_calls": 13,
      "story_input_test_calls": 6
    },
    "rules": [
      "All actual named and Self builders migrate. Declaration matches are retained in occurrence lists and explicitly are not extra initializers.",
      "Preserve ordinary None, inherit only same actual observer; no account selection from cursor or observation.",
      "Exact source file names and line citations bind frozen source only. Current F405 provider uses corresponding same substantive core at its own source lines."
    ],
    "counts": {
      "WordParagraphReadOutput_literal_or_destructure": 17,
      "FieldProducerRead_literal": 14,
      "ControlSourceCursor_named_literal": 3,
      "ControlSourceCursor_self_builder": 2,
      "SourceSnapshots_named_literal": 34,
      "NativeParserCoordinates_named_literal": 3,
      "NativeParserCoordinates_self_builder": 2
    },
    "hld_impact": [
      "docs/hld/03-architecture.md",
      "docs/hld/04-opc-and-packaging.md",
      "docs/hld/10-bindings-spec.md",
      "docs/hld/12-testing-strategy.md",
      "docs/hld/14-development-backlog.md"
    ],
    "source_mutation_sites": {
      "text.rs": [
        10690,
        12211,
        16922,
        19591,
        22124,
        29160,
        30428
      ],
      "rule": "Existing substantive Arc::make_mut source sites retained unchanged. A Weak-only make_mut may move allocation, but adds no raw Vec clone when strong_count was one. Strong-count COW already clones on the old path. Count retained owner footprint; no exact allocator or RSS claim."
    }
  },
  "safe_pairing": [
    {
      "site": "S1",
      "old_binding": "text.rs16523",
      "stage": "after actual empty simple Field binding, no Weak/Source Arc",
      "final": "same wrapper16475 after body Ok(Some) and old mapped.register16481, before wrapper returns"
    },
    {
      "site": "S2",
      "old_binding": "text.rs16605",
      "stage": "after actual ordered simple Field binding, before remaining old ordered-result bookkeeping",
      "final": "same wrapper16475 after old body and mapped.register succeed"
    },
    {
      "site": "S3",
      "old_binding": "text.rs16707",
      "stage": "after actual comment/physical-cache simple binding",
      "final": "same wrapper16475 after old body and mapped.register succeed"
    },
    {
      "site": "S4",
      "old_binding": "text.rs16801",
      "stage": "after actual final simple binding, before old summary assertion",
      "final": "same wrapper16475 after old body and mapped.register succeed"
    },
    {
      "site": "S5",
      "old_binding": "text.rs20543",
      "stage": "after complex binding, Weak-free only",
      "final": "after old20557 get_mut block,20566 budget, registry/publication, annotation/cache and summary, after valid20685; if valid before actual parsed moves20700/20711/20719; invalid drops candidate without Weak"
    },
    {
      "site": "S6",
      "old_binding": "text.rs19591 final complex source bookkeeping",
      "stage": "after source identity bookkeeping and all existing registry/route/summary work in publish_complete_complex_result",
      "final": "after19649 route relocation and old19653 summary block, before successful function return19661"
    },
    {
      "site": "S7",
      "old_binding": "text.rs22136 grouped binding",
      "stage": "after entire22124..22151 mutable-source block ends, using actual final group slot/holder",
      "final": "after existing22154..22177 registry/publication bookkeeping, at end of that actual per-Field iteration before22179"
    }
  ],
  "counts": {
    "semantic_pairing_sites": 7,
    "candidate_preparation_expressions": 7,
    "weak_finalization_expressions": 4,
    "simple_body_new_private_output_callers": 1,
    "field_span_runs_production_callers": 1,
    "field_span_runs_used_legacy_test_callers": 1,
    "recorder_new_self_initializers": 1
  },
  "private_transport": {
    "candidate_type": "FieldInputPairCandidate",
    "candidate_members": [
      "state:Arc<Mutex<FieldInputReadState>>",
      "holder:Arc<OnceLock<Arc<FieldProducerConstructor>>>",
      "slot:usize",
      "site:u8",
      "source_identity:usize"
    ],
    "simple_body": "existing parse_simple_field_body gains seventh output operand &mut Option<FieldInputPairCandidate>; only wrapper16466 calls it",
    "simple_wrapper": "one local optional candidate, consumed after mapped.register; all four construction branches share this existing post-Result consumer",
    "group_last_operand": "Option<(&[Option<Arc<FieldProducerBinding>>], Option<&FieldInputReadObserver>, Option<&Arc<OnceLock<Arc<FieldProducerConstructor>>>>)>; eight arguments total; actual caller supplies observer and live constructor completion holder, used test retains None",
    "recorder_member": "input_read_work:Option<Arc<Mutex<FieldInputReadState>>>; new() initializes None; only retained_input_observation attaches its actual read state after unlocking it",
    "stage_operation": "FieldInputPairCandidate::stage(&Field, &FieldInputReadObserver, &Arc<OnceLock<Arc<FieldProducerConstructor>>>, site:u8) -> Option<FieldInputPairCandidate>; same substantive validation for all7 sites, no forwarding method"
  },
  "none_paths": [
    "observer None does not stage or clone handles",
    "old Some constructor bindings with no observer preserve assignment and do not stage",
    "F405 Body parent Some with observation None keeps same numeric parent and no enrollment",
    "output-normalization/scoped contexts remain observer None unless their actual old original reader supplies it"
  ],
  "receipt_operations": [
    "append_input2671",
    "append_field_source2758",
    "finish_frame2962",
    "record_control3065",
    "complete_selected3257",
    "completed_observation3512",
    "intern_input2578"
  ],
  "public_surface": "Only proposed FieldInputReadWork adds9 usize fields. Existing public endpoint signatures and no-reset observation remain as COMPLETE3."
}
```
