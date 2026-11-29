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
