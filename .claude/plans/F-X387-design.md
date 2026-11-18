# F-X387, Track supported run formatting changes within protected owners

**Status**: draft
**Sprint**: S96.1
**Size**: L
**Depends on**: F-X386
**Test gate**: regression

## Problem

Q-S961-INT-139 registers intake C10/C16/B15/B16. This is an intentional expansion of comparison support. The existing formatting diagnostic and original-biased result outside the qualified support domain are public behavior, rather than a newly discovered failure of the diagnostic API. The pinned PR450 head is `d3c5dc4e793273af0879cb3b19e3884e925df657`. Intake MATRIX and PR body hashes are recorded in INPUT-PINS.json and the canonical readiness packet. Contributed claims are not a current RED result.

Two current shortcuts prevent direct run formatting publication. In comparison.rs:18065-18095, the equal-content complex-paragraph branch diagnoses run differences, invokes child controls, discards their returned XML and republishes original source. At :20009-20029, the default Run control child branch similarly diagnoses properties and republishes the original run. Word and Character take a different attributed path at :15356/:19986. Their existing granular publication must retain its emitted-run cardinality and source cuts.

The canonical protected-formatting readiness packet is documentary discovery. Its description of F386 as draft is historical. F386 is now approved at plan SHA256 `cbb18f955a08bb5125924402df80671bf1b5c1189b218865e232cf224f6eb79b`, but its provider implementation and LOCAL completion are pending. No F387 implementation, actual RED, successful new comparison or provider completion is claimed here.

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

Use existing files and private callables. No new trait, module, feature flag or public API is needed. The provider signature relied on is the approved future F386 signature, not the older current source signature:

```rust
fn compared_run_xml(
    original: &CT_R, edited: &CT_R,
    sources: [Option<&RunSource>; 2],
    selection: Option<RunSourceSelection<'_>>, location: &str,
    destination_parent: &NamespaceBindings,
    metadata: &mut Metadata<'_>, diagnostics: &mut Vec<ComparisonDiagnostic>,
) -> Result<String>;
```

1. In compare_complex_paragraph's equal-content, no-Field shortcut at :18065, retain the existing SourceMetadata::paragraph_contains_fields checked read and paragraph-formatting diagnostic policy. Preserve the existing matched control traversal and errors before introducing fallible run-property publication. Keep the returned child-control XML rather than discarding it. Each control is compared exactly once through compare_control, using its existing original source acquisition and compare_control_from_xml checks at :19481-19542. Stage each returned replacement and its actual leaf publications locally. Do not call compare_granular_controls afterward and compare the child a second time.
2. After the old child checks succeed, derive the original paragraph source and actual modeled run spans using the same source machinery as the existing complex path at :18110. Qualify each supported delta using the actual paired RunSource entries from the two SourceSnapshots, structural/raw boundary admission, and each source's parent bindings. Publish each qualified whole physical run through F386. Retain untouched runs and original pPr bytes. For unqualified differences retain the old run diagnostic and source. Do not use zip equality as the source witness.
3. Rejoin run replacements and staged control replacements against the original paragraph's direct physical child ranges. Validate actual span cardinality, disjointness and source correlation before mutation. Use existing replacement/source-child machinery and splice_leaf_publications with the actual combined ordered ranges and child leaf vectors. Preserve raw gaps, zero-width field boundaries where applicable, and original physical child order. Never patch an edited parent or infer an unobserved span from an ordinal. Since the shortcut excludes Fields, virtual Field mapping is not introduced here. If a child correlation needed to apply a new successful result is contradictory, refuse atomically after the old child checks. Build only a staged String before package commit.
4. Maintain diagnostic order as paragraph, run order, then child-control order. Stage child diagnostics locally while the old child checks execute. Append them after the final run residual diagnostics. Do not replay checked reads or child comparisons to recover ordering. Existing revision allocation within children remains single-pass. New run revision ids may follow those child allocations and remain allocator-owned unique ids, with no promise of an invented semantic ordering by numeric id.
5. In compare_control_content's same-content SdtContent::Run branch at :20009, call F386 for an admitted supported delta with both actual sources, current destination_parent, existing selection policy and location. Keep Field dispatch before this branch. Keep uses_attributed_run_path before both. Preserve original-source fast return for equal unchanged runs and existing source-biased residual behavior. Text-different runs still use paired_run_replacement.
6. Do not change compare_granular_paragraph, coalesced_granular_alignment or compare_control_runs_with_options grouping. Verify that all existing F386 callers, including these granular ones, pass actual paired property_sources for cloned/merged units and the selected raw/typed ranges, rather than trying metadata.run_source on a clone address. This is provider composition verification, not a second F386 implementation.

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

The original lower outer shared-span map is literal. SB has modeled coverage 2 and `[Some(prefix L), None(Field)]`. SE has coverage 2 and `[None(Field), Some(suffix R)]`. SM has coverage 3 and `[Some(prefix L), None(Field), Some(suffix R)]`. MX is one pure-marker Field entry, with coverage 1 and `[None(Field)]`. Its cached paragraph separately owns a plain run and inline control. Some fragments are materialized actual physical source shells retaining their root attributes and qualified opaque text attributes. None is the virtual Field entry, never an invented whole-run property source. These maps follow field_span_parts/field_span_at and field_source_run_fragments_at at text.rs:22862-22902/:23013-23070. The existing two-field lower regression at :37786-37835 independently specifies the analogous five-entry `[Some, None, Some, None, Some]` coverage and source properties. It is source evidence, not execution credit for these new fixtures.

The cached result preparation at comparison.rs:21733 takes the actual ordered owner projection when available, otherwise only the proved current contiguous physical-run owner. tracked_field_result at :21785/:21816 builds fresh local source owners from the real outer occurrence. Its synthetic paragraph covers only the actual cached result. Boundary L/R are outside and receive zero new property revisions. No nested Field is present, so the stricter nested-result anchor at :22012/:22032 is not bypassed or falsely called an admitted shared nested anchor.

| Fixture | Exact cached-result physical owner map | Run/default revisions | Word revisions | Character revisions | Accept destination | Reject destination |
|---|---|---|---|---|---|---|
| SB | One actual result run A, one paired source range | 1 | 1 | 1 | A italic with original x:note, L unchanged | A bold with original x:note, L unchanged |
| SE | One actual result run A, one paired source range | 1 | 1 | 1 | A italic with original x:note, R unchanged | A bold with original x:note, R unchanged |
| MX | Plain actual result run A plus one actual inline-control result run one two, pure markers | 2 | 4 | 8 | A and each emitted control fragment italic, original x:note and control tag unchanged | A and each emitted control fragment bold, original x:note and control tag unchanged |
| SM | Two physical result runs A and B inside shared boundaries | 2 | 2 | 2 | A/B italic, original x:note, L/R unchanged | A/B bold, original x:note, L/R unchanged |

SB/SE keep A whole through the existing paragraph same-signature path. MX has one whole plain result run in all modes, plus the existing control 1/3/7 emitter, hence literal 2/4/8. Word control fragments are one, space, two. Character fragments are o, n, e, space, t, w, o. Expected selected revision kinds are exclusively run-property revisions at those owners. No outer prefix/suffix property change, text del/ins or Field instruction/form change is expected. Exact rPr ordering, scopes, original opaque payload and source cuts apply separately to every emitted owner. Inspect the actual owner paths/ranges and pending XML, then selected-id and all A/R destinations after pending save/reopen. Do not count a virtual Field or diagnostics as the owners.

Two negative source-proof controls are required. N194-shape starts from SB and changes only the captured outer prefix model content after parsing, before calling the lower bridge, so the actual retained split shape no longer equals its captured shape. field_source_run_fragments_at(0) must be None, as the analogous existing clear-content control at text.rs:37831-37835 states. No comparison success is inferred from this deliberately stale lower owner. N194-anchor invokes existing private actual_field_result_range on the literal SB/SE shared physical boundary source, under its declared Word scope, in a source-level test. This asserts the helper boundary only, not an unproved public nested-occurrence route. The exact existing errors are respectively `nested result anchor has a shared or partial begin run` and `nested result anchor has a shared or partial end run` at comparison.rs:22012/:22032. Those are negative anchor cases, not permission to reject the nonnested positive SB/SE. Existing two reads, source-role checks and Field budget effects remain required.

A combined shared-boundary plus inline-control result is an explicit imported-state boundary. Root clarified that A6 requires simple/complex/nested/shared ownership cases, not a complete Cartesian product, so this combination is not a newly promised successful expansion. text.rs:14202-14209 requires pure marker geometry for ordered complex result ownership. The existing test at :50187-50194 explicitly keeps a shared begin under the previous projection boundary, without ordered_result. Therefore the combined input obtained by adding SB's prefix and SE's suffix to MX cannot be asserted to have MX's cached control projection. Do not call its result 2/4/8 on the basis of equal visible content. Keep its existing parser/comparison behavior unchanged. The exact current public disposition remains a bounded factual blocker for the imported-state consumer map, pending source-applicable characterization. This is separate from the source-defined SB/SE/SM and MX positives, which remain mandatory. No broader lower parser/support expansion is authorized implicitly by this plan.

The precise fallback does not prove public refusal. cached_result_owner_projection at text.rs:6670 returns None when ordered_result is absent. cached_result_physical_runs at :7359 can still supply current typed/simple/parsed physical runs, so prepared_field_result_owner at comparison.rs:21733 does not fail merely because the ordered projection is None. For the combined literal input, however, text.rs:15860-15934 records the inline control as needing a current owner, fails pure-marker qualification, and declines complex grouping at the retained typed boundary. It may consequently never dispatch as the virtual Field required by tracked_field_result. No source fact from this helper chain alone establishes the eventual public paragraph/raw-owner diagnostic, revision count or refusal. Root's bounded characterization must record that actual route and preserve its existing behavior, without inventing flattening or a new parser admission.

These XML maps and numeric counts are source-derived expectations, not actual observed current/fixed results. Before implementation, a bounded source-applicable characterization must verify the unresolved combined input disposition and verify the outer maps, cached owner projection and actual dispatch for SB/SE/MX/SM, including MX's retained inline control and the shared source boundaries separately. If a lower reader does not admit the specified source grammar or yields a different current physical owner, approval remains blocked until the contradiction is resolved from actual records. No positive fixture may be silently removed or relabeled unsupported. The required probe contract is exact at the end of this plan.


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

Root registered the genuine LOCAL F387 -> F386 provider edge after independent full product contract pass2 f35c92c8. The plan header and HLD now name F-X386. This is dependency metadata adoption only, with Q194 characterization still blocking design approval. Before claim or implementation, F386 must have actual scoped validation, current meaningful RED/GREEN, zero-finding independent microscope, completed LOCAL handoff and integration as an ancestor of the F387 tree. Plan approval alone is insufficient. F387 must verify exact integrated provider signatures and source/selection/compositor behavior before changing its two shortcuts. A changed provider contract returns to design review.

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
| A11 | Unchanged/no-op, text-plus-format, ordinary controls and held revision donor | Existing ordinary counts and routing retained, zero actual revisions on genuine no-op and second compare against each independent destination policy baseline, separate repeat-resolution count zero, held revision refusal unchanged despite ignore flags | All consumers | protected_formatting_ordinary_controls | Existing corpus/hash harness |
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

The feature gate is regression. Add modules to the existing integration regression entrypoint rather than another tests binary. Names above are planned, not executed evidence. Reduce and pin each current failure against an actual identified applicable old source before implementing. Obtain actual GREEN, source sweeps and discriminating mutants on the fixed identified source. A mismatch in inherited or opaque expectations must be resolved from actual source rather than redefined as a passing test.

| Timing | Category | Test | Asserts |
|---|---|---|---|
| Local before source change | regression | A1/A2 actual old-source cases | Current qualified Run shortcut failure, existing Word/Character count characterization and genuine diagnostic/revision separation |
| Local fixed source | regression | A1-A11 named groups | Both destination semantics independently, pending and resolved save/reopen, second compare against each independent policy baseline, all actual revision counts |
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
- [ ] Root adopts the exact bounded Q194 factual characterization before design approval.
- [ ] F386 completed and integrated provider proven before claim, exact source and signature rechecked.
- [ ] Current RED and old ordinary/granular characterization frozen with actual receipts.
- [ ] Two shortcut changes implemented with single-pass child checks, original authority and transactional leaf publication.
- [ ] Actual per-mode owner cardinalities and both destinations verified, including pending reopen and source shape.
- [ ] Mutants and scoped gates passed with source identity, independent microscope repeated to zero defects, smells and nitpicks.
- [ ] HLD impact implemented and progress checkpoint/handoff prepared under workflow.
- [ ] Final integrated Word/schema/installed/resource/SemVer/CI debts remain explicit until actual INT acceptance.

## Open questions

Q-S961-INT-194 and Q-S961-INT-195 are registered and adopted by Root. The selected contracts above address their source-shaped fixture and subsequent-comparison requirements. No user decision is requested. Root registered the F386 dependency after independent pass2. Actual F386 LOCAL completion and integrated ancestry remain required before claim. All actual execution and final oracle evidence remain pending.

### Explicit bounded characterization blocker

Q194 source expectations cannot be represented as actual successful characterization. Before approval, Root must obtain a bounded authentic Native observation for exactly SB, SE, MX and SM on pinned applicable source. This is a documentary probe request, not execution authority from this plan. Admit no unbounded sweep, extra benchmark or provider implementation. The probe must report original and edited lower outer bridge coverage and Some/None vector, each materialized outside source hash/bytes, prepared cached owner runs/controls, actual outer input roles/owner paths/source ranges, and chosen Run/Word/Character dispatch. Also inspect the combined shared-boundary/control input as a separate unresolved case. Report whether ordered_result exists, whether the inline control remains in prepared_field_result_owner and whether the exact actual sources/ranges can be established. Retain any refusal unchanged, without relabeling it successful admission. Record old current-source actual pending revision kinds/counts and diagnostic tuple separately, without requiring the unimplemented new counts to pass. Record independently expected literal 1/1/1, 1/1/1, 2/4/8 and 2/2/2 as assertions for the future fixed source, plus both planned destination baselines. N194-shape must observe None. N194-anchor must retain its exact existing private-helper error, with no invented public-route assertion. Preserve original/edited package identity and all raw receipts. No current RED, successful support or approval can be inferred from source inspection alone. If the actual MX control projection or shared source shape differs, return the factual blocker to INT before revising the selected fixture contract. Root must grant and independently adopt any runtime/controller work through its separate protocol.
