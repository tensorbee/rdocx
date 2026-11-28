# F-X384, Preserve equivalent split text within controls fields and text boxes

**Status**: draft
**Sprint**: S96.1
**Size**: L
**Depends on**: none
**Test gate**: regression
**Readiness**: current canonical revision3 draft. The current-source continuation below supplements the retained revision2 mechanism and clean bounded review. Actual default-host/read/error characterization and independent complete contract closure remain pending. No product implementation or approval is authorized.

## Problem

Q-S961-INT-136 and intake C09/C15/C19 require equivalent text and proved effective, explicit and source formatting to compare without revisions across five independently qualified owners. Ordinary paragraph coalescing is insufficient. Inline controls have their own publisher at comparison.rs:19525 and :20049. Textbox projection is currently entered only under ignore_formatting at :23788. Field results use actual outer occurrences and an inner comparison that explicitly retains formatting at :21778 to :21849. A producer-only equality change cannot satisfy the independent destination guards at :8228 and :9450.

PR450 verified regression_test.rs:413258 supplies an inline-control one-versus-three bold fixture and a real text-change control. PR450 body.md:218 to :225 reports whole-shape VML revisions and DrawingML/complex/simple-result refusals. Those are historical donor claims, not current reproduced RED. No execution occurs in this preparation.

## Spec reference

- docs/hld/03-architecture.md, physical story byte coordinates, shared styles and cell edits, and staged owner lifetime. A borrowed value or signature grants no Source or publication authority.
- docs/hld/04-opc-and-packaging.md, Checked Word operation source ownership at :2494 and qualified field/result preservation. Actual source readers, namespace frames and resource guards remain authoritative.
- docs/hld/10-bindings-spec.md, comparison physical provenance and result-only Field publication at :5620 to :5687. Ordinary same-instruction/form comparison retains the actual result owner and original shell. Accept and Reject guards remain independent.
- docs/hld/12-testing-strategy.md, native/installed, source-bound original/fixed, artifact, deterministic hash and final integrated qualification obligations.
- docs/hld/14-development-backlog.md:10381, complete F384 registration including C09, C15 and C19. No acceptance reduction is proposed.
- F279b A279-3 and F291 ordinary paragraph equivalence and output-shape contracts. Their protected-owner limits remain binding.

## Approach

### Selected source-owner mechanism and boundaries

Keep all production changes inside the existing comparison implementation and its existing test carriers. Do not add a module, trait, generic, feature, public method, reader cache or reusable equivalence certificate. Retain the ordinary paragraph route. Add owner-local VALUE comparison only after the existing owner-specific Source, shell, Field, namespace, graph and metadata qualification has completed. Equal visible strings never select a source owner.

A positive owner result means that the operation publishes that actual original owner's bytes, with no new revision IDs. The compared content may have different run segmentation only inside the already paired owner. It does not rewrite either input, coalesce physical owners, reuse a cached reader result, or mint Source/Field authority. A real edit continues into the existing tracked publisher with unchanged original/edited roles. Unavailable equivalence follows the existing checked continuation. Existing parser failures remain errors, not unavailable equality.

The finite value domain is a sequence of compatible Text/tab/break stretches separated by exact atomic shell/cut tokens. Adjacent scalar spans can share a value segment only when direct Option<CT_RPr>, source-root facts, namespace meaning and the effective-format context agree. None and explicit empty properties remain different. Empty text and whitespace still carry formatting. Preserve the current Run xml:space edge policy in coalesced_paragraph_signature at :14759. Unicode Character means Unicode scalar, not grapheme. Do not use global Field, CT_Sdt or drawing equality to infer physical equivalence.

The concrete proposed carrier and callable contract is specified in Revision2 source closure below. It supersedes the preparation1 Boolean-only proposal and its B1 to B4 placeholders. All proposals remain unimplemented. The remaining characterization is a finite source-bound Native task, not a request to implement the product algorithm or an assertion that source-only inspection observed its runtime behavior.

### Five owner routes

| Owner | Existing route and required inputs | Proposed equality boundary and real-edit continuation |
| --- | --- | --- |
| Inline control | compare_control_from_xml :19525, actual control_source, control property signature/metadata diagnostics, sdtContent source span, original/edited run sources, raw cuts, cloned Field binding/unbinding | Compare compatible stretches only inside the paired inline sdtContent after source and raw attribution. Preserve its exact shell and original bytes on equality. Retain both direct run/raw and mixed fallback continuations, including non-run children as exact barriers. |
| VML textbox | paired_run_replacement :23756, selected raw local/ordinal/boundary, qualified policy_textbox_intervals and actual path, host association :24135, SourceSnapshots and SourceMetadata :24192 | A new default-formatting owner-local decision must reuse actual paired-host discovery without enabling ignore_formatting. Equal content may substitute original inner content only after complete host/shell/graph proof. Real edits retain geometry/raw/source and actual leaf restoration. Use the revision2 EquivalentResplit path, preserving the original route for non-admitted input. |
| DrawingML textbox | Same paired route with complete typed Drawing selection or proved AlternateContent/raw association. Partial scalar drawing selection already refuses at :24100 | Require exact host role/path/graph/geometry/opaque shell outside qualified Word txbxContent, fresh nested models and actual drawing reconciliation :24425. No raw_xml-omitting drawing signature may substitute for Source. Inline, anchor and AlternateContent need separate controls. |
| Complex Field result | compare_field_xml :20726, actual form/instruction/source facts, prepared_field_result_owner :21733, actual outer FieldSourceOccurrence, input roles and story, real wrapper and per-role snapshots :21810 | Decide only inside the qualified current result owner after instruction/form/lifetime/raw metadata and graph checks. Preserve begin/separate/end, shared-run detachment and original result shell. Continue tracked_field_result for real edits. Keep inner ignore_formatting=false at :21849. |
| Simple Field result | Same qualified Field route, actual simple form and fldSimple source interval after optional fldData | Preserve root/lexical instruction/flags/fldData/order. Multiple ambiguous fldData remains refused. Do not equate simple and complex by display. Instruction or form changes retain existing complete-field conversion and its witnesses. |

No immediate parent is inferred from an arbitrary enclosing ancestor. Inline control, textbox Word story and Field result wrappers retain their current schema-qualified grammar, exact namespace scope and imported source policy. Foreign lookalike roots/attributes remain foreign. No new XML authoring or relocation operation is added.

### Effective formatting decision

Document::effective_run_properties and effective_field_segment_properties at document.rs:50618 and :50628 use the shared cascade at :50636 to :50655 to resolve the real paragraph's styles, defaults, paragraph-mark and direct properties. style::resolve_run_properties at style.rs:1014 to :1053 additionally follows paragraph/default/character and linked-style chains. Metadata at comparison.rs:698 has no document/style context. Synthetic Field and textbox paragraphs do not acquire the real containing paragraph merely because they contain equal runs.

Use these existing semantics, not a second cascade. Direct Option<CT_RPr> equality remains required independently of effective equality. Equality of a complete immutable inherited context plus the real owning paragraph context can establish equal effective values, but different style/default graphs with equal IDs cannot. Conversely this draft does not claim that different graphs imply different effective values. Revision2 carries borrowed actual styles and per-physical-paragraph context slots, with explicit synthetic-result inheritance and clone rebinding. This proves the context from actual owning inputs rather than requiring identical style packages.

Do not add layout, font or render context to comparison. Effective formatting here refers to the existing native run-property resolver, with opaque/direct/source facts checked separately. Unsupported or unknown facts keep the checked continuation. Any required broader effective-property semantics must be specified and independently reviewed before approval.

### Destination consistency

normalized_package and GuardProjection must consume the same bounded owner value rule with their OWN actual resolved/source owner inputs. A producer's Boolean or ID cannot authorize a guard exception. GuardField::of at :8891 currently records effective_display_field_segments as a segmentation-bearing vector alongside form/instruction/flags/nested Fields/graphs. Revision2 replaces only the segmentation-sensitive value component after actual occurrence and direct/effective/source-format proof. All other Field facts remain exact. No global Field PartialEq change is proposed.

GuardProjection currently retains a separate host inspection clone only for ignore_formatting (:9475). Revision2 describes the default-formatting qualified textbox view and the independent guard projection. Host source bytes outside the admitted interval remain strict. The complete package/type/relationship shortcut :1761 remains after real acceptance and rejection, zero new IDs and exact package equality. It is not an early no-op bypass.

### Actual reads, errors and resource work

All existing actual source readers, SourceSnapshots::paragraph/body, Field preparation and association, raw attribution, namespace/graph checks and required resolution/restoration happen in their original causal order. restore_resolved_leaf_occurrences :13558 retains source_content_model per group, actual resolved payload parsing, projection action validation, physical overlap and shell/property/context checks. No batching, eliminated read, cached Field construction or parser timing credit is authorized. C19 remains coordinated with F294's actual work controls.

Keep first-error identity/order and staged transaction atomicity. A failure leaves the whole caller, related package graph, held revision state and live binding generation unchanged. Do not turn a late source failure into a successful no-op. Checked memory/work limits remain unchanged. No constant entry counter can represent work in a variable traversal. Temporary profiles, if B1/B2 require them, must have exact lifetime, allocation and accounting contracts before approval. They cannot survive the comparison operation.

## Consumer map

| Consumer | Actual entry/defaults and outputs | Required common rule and lifecycle |
| --- | --- | --- |
| Native | Document::compare :1128 delegates default ComparisonOptions to compare_with_options :1138. Default granularity is Run, all ignore flags false and no ignored stories | All five owners, Run/Word/Character, true revision membership, exact original no-op bytes, both literal resolved destinations, pending save/reopen, repeat resolution and subsequent comparison |
| Installed Python | crates/rdocx-py/src/document.rs:15256 compare, granularity='run', all ignores false, ignored_stories=None, edited/author/timestamp unchanged. Clones staged inner, builds native options, compares bytes, publishes only when changed | Same actual Native-produced inputs. Actual diagnostics tuple is separate from story_revisions. Held handles/atomic refusal, fresh and reopened values, wheel/interpreter/extension identity required |
| CLI | crates/rdocx-cli/src/main.rs Compare and commands.rs:2037 compare_with_options. Native options and actual public revision accounting remain authoritative | Same files and owner cases, real output bytes and exit result. No CLI-only normalized oracle |
| Field readers and resolver | Actual current Field result preparation, compare_field_xml, tracked_field_result, per-role snapshots and accept/reject operations | Preserve instruction/form, nested/shared shell, source and graph. No Field reader elision or global equality weakening |
| Guard/source publishers | SourceMetadata, GuardField, GuardProjection, normalized_package, paired-host publisher and restore_resolved_leaf_occurrences | Independently qualify resolved owner context. Prove equality cannot escape to same-valued adjacent or wrong-part owners. No boolean receipt from producer |
| Serialization/render/public package | Actual to_bytes/from_bytes, accepted/rejected reopen and deterministic render when required | Package/relationship/XML preservation and existing hash gates. Native application behavior is separate final evidence |

## Behavior contracts and evidence

Public signatures, options, errors and return types remain unchanged. Rust compare returns Result<Vec<ComparisonDiagnostic>>. Python returns its existing tuple and native-to-Python exception mapping. CLI retains its existing arguments/report/output contract. No new public API, flag, numeric scale, unit conversion, rounding or accepted input limit is proposed. A behavior expansion inside already supported comparison is intentional and requires a labelled reviewed behavioral commit. Public dependency/API changes discovered during closure require a revised plan and three-host SemVer union, not incidental introduction.

| Imported state or policy | Required observation |
| --- | --- |
| Exact no-op owner | No actual revisions, no diagnostic-as-revision substitution, exact original bytes before/immediately after/save/reopen |
| Real text or direct-format edit | Not swallowed. Actual revisions and exact accepted edited/rejected original formatting/text/graph. F387 unsupported formatting expansion is provider-dependent if required, not silently treated as equal |
| None/imported empty/opaque rPr | Distinct direct/source states remain observable. Qualified generated-empty provenance belongs to F386 and is not guessed |
| Field complete/shared/nested/incomplete | Actual shell lifetime and prior success/refusal retained. Simple versus complex dispatch and instruction changes remain substantive |
| Raw/metadata/shell/relationship difference | No coalescing across it. Foreign QName, same rId in another part, geometry and unsupported drawing retain actual source behavior |
| Ignore policy | Exercise each actual ignore and supported combination. No global flag flips to enter textbox projection. Field result inner formatting policy retained |

## Acceptance criteria

All criteria remain mandatory. Local and final evidence are pending, not observations.

| ID | Registered input/promise | Required evidence |
| --- | --- | --- |
| A384-1 | C09 exact verified one-vs-three bold inline-control fixture, default plus explicit Run/Word/Character | Actual story_revisions empty and exact original XML/retained package members immediately and after reopen. Real-edit companion revised |
| A384-2 | C15 separately VML, DrawingML, complex Field result and simple Field result, each one-vs-three equivalent split and all three modes | Same true zero-revision/original-byte result as A1. No context replaced by another fixture or count-only claim |
| A384-3 | All five same fixtures with real word substitution, property changes and both destinations | Actual pending revisions, independently resolve Accept and Reject, save/reopen literal text/properties/graphs and unrelated source bytes. Unsupported prior errors remain explicit until required provider supports them |
| A384-4 | Direct/effective/source formatting discrimination | None, explicit empty imported, same bold, changed bold/italic, same style ID changed definition/defaults, equal effective values with unequal opaque/explicit facts, paragraph-mark inheritance and linked/default styles |
| A384-5 | Exact physical association and grammar | Adjacent identical owners, nesting, body/related stories, duplicate occurrences, same rId in different parts, VML/DML inline/anchor/AlternateContent and foreign lookalikes. Wrong owner never receives equality |
| A384-6 | Field lifetime and representation | Complete/incomplete/nested/shared begin/end, separate spans, fldData zero/one/many, instruction/form/dirty/locked/legacy transitions and actual result origins. Existing source/error policy retained |
| A384-7 | Protected content and representation | x:metadata t/r/rPr, unknown children/attrs, raw/comment/PI/marker barriers, source cuts, xml:space, tabs/breaks/empty text, Unicode scalar edges and held revisions preserved |
| A384-8 | Existing policy options | Each ignore flag and supported combinations plus ignored textbox story, default versus explicit Run, inner Field formatting exception and ignored-owner protection |
| A384-9 | Source/error/atomicity | Wrong/stale source, missing frame/role, malformed namespace/Field/graph, late checked refusal and resource bound. Same first cause and complete caller/held/live state unchanged |
| A384-10 | Composition lifecycle | After real edit resolve each direction independently, save/reopen, compare again to its actual intended input. Repeat resolve separately tested. Imported empty negative preserved. Any F386 generated provenance requires actual provider qualification |
| A384-11 | C19/F294 real work | Actual per-group source parses, Field constructions, parent/occurrence correspondence and work transcript retained. No batching or skipped-reader credit. Same no-op/real-edit/error outcomes |
| A384-12 | All real consumers and final union | Native, installed Python, CLI same inputs and exact artifacts. Existing seven samples, all 49 immutable hashes, full resources/provider authority, Word16.115 and integrated sprint gates remain due |

## Test plan

Use existing comparison libtests and crates/rdocx/tests/regression_test.rs carrier, existing Python and CLI carriers. Do not add a new integration binary. First retain source-bound old/fixed identities and reproduce each actual expected failure or old result. A historical donor code assertion is not current RED. If an old control already passes, record actual source/outcome rather than invent failure.

The E1 to E11 table in the pinned F384 readiness FACTS is retained as a minimum matrix, mapped respectively to A1/A2, A3, A4, A5, A6, A5/A7, A7, A8, A9, A10 and A11. Add the following decisive assertions to those same tests:

- Exact same style ID with different real docDefaults/style-chain values must not gain equality from direct rPr alone. A synthetic paragraph with the wrong parent style is the negative control for B1.
- A passing producer no-op must also pass both independently observed package guards. Same text with a different actual Field display property/graph/flag remains unequal. A segmentation-only guard mismatch must be discriminated without suppressing nested facts.
- Default/nonignore VML and DML fixtures must genuinely enter the new qualified owner route. A test that sets ignore_formatting cannot close A2. Keep shape geometry and opaque neighbor edits as strict controls.
- Preserve required checked reads before any no-op return. Test a later failing Source/Field/namespace operand on equivalent visible text and assert original first failure plus entire held state.
- Empty diagnostics alone is never enough. Assert native actual revision collection, output member bytes, exact named accepted and rejected text/format, and reopened revision state.

Meaningful mutants must independently remove physical owner/path checks, replace effective context by direct properties, collapse None/empty, allow cross-cut coalescing, ignore a Field source/flag/graph fact, leave a guard segmentation-sensitive, skip a required reader and enable the default route by ignore_formatting. Each must be killed by its named discriminating assertion. Do not record mutant success before actual controls and genuine runtime.

After implementation and required HLD edits, use the normal RED/fixed/sweep/mutant/microscope/verify/prepare/integrate lifecycle. Independent microscope passes repeat to 0 defects, 0 smells and 0 nitpicks. Use pinned Rust1.97.1 and locked/offline/jobs2/RUST_MIN_STACK8388608, distinct owned tree targets and actual log/wait/artifact evidence. No CARGO_TARGET_DIR sharing, baseline recording or cargo clean. Installed Python uses an actually identified wheel and interpreter. Source-only draft work claims none of those outcomes.

## Dependencies and readiness

Formal HLD dependency remains none. F291 and F279b are completed preservation contracts, not mechanisms permitting new protected-owner normalization. F294 owns actual leaf-read/work context. F385 owns source correlation near drawing/Field boundaries. F386 owns generated empty-rPr provenance. F387 owns real formatting tracking expansion. These neighboring source/spec responsibilities are not fabricated completion or stack dependencies.

Before approval, establish whether any required A3/A10 fixture genuinely consumes F385/F386/F387. If so Root must adopt the concrete LOCAL/final provider gate and formal dependency through independently reviewed contracts. Dependent approval follows provider contract approval. Claim/implementation requires actual provider readiness and required integrated ancestor. A donor branch stack is never that evidence. This draft may not declare those stories Done or silently reduce their acceptance.

## Risk routing

| Trigger | Matched obligations |
| --- | --- |
| Parser/serializer and XML multi-context composition | HLD04 and HLD06 preservation/sequence guidance. Exact qualified owner and parent grammar, namespace/raw bytes, no new relocation, actual original/save/reopen opaque-source controls |
| Shared semantic behavior and cached/projection facts | Canonical differential-testing composition guidance. All five publishers and independent guards, real source context, held/fresh/reopened values, direct fact-changing edits and same-input Native/Python/CLI |
| Compatibility/grammar/empty states/contributed acceptance | Pinned PR450 source and original claims separated, C09/C15/C19 mapping, zero/one/many fields/owners, imported defaults/empty/foreign and first-error atomicity |
| Bounded edit/work | Existing checked resource and F294 readers retained, no claimed performance win. Any added profiles get exact allocation/lifetime/work controls before approval |
| External/native/installed qualification | Pin oracle/version and artifact. Donor or internal agreement is not native parity. Word16.115, installed suites, deterministic render/hash and final resource union remain pending |

No new public symbol, dependency, binding implementation, unit conversion, theme rule, feature, crate/module or release action is proposed. If closure earns such a trigger, revise routing before approval. Final integrated riders run once under the sprint workflow. No external publication is authorized by this story.

## HLD impact

Before source freeze, scoped verification, handoff and integration, update exactly:

- docs/hld/03-architecture.md, read-only real owner/effective-context flow and absence of Source authority from value equality.
- docs/hld/04-opc-and-packaging.md, qualified split-equivalence publication, source-shell/read/graph/error preservation.
- docs/hld/10-bindings-spec.md, unchanged signatures/options plus five-surface no-op/real-edit/destination contract and Field boundaries.
- docs/hld/12-testing-strategy.md, full discriminators, actual source/runtime/artifact and final native/installed/work debt.
- docs/hld/14-development-backlog.md, actual implemented scope/provider dependencies/test gate without historical changelog prose.

No HLD edit or status change has occurred in this preparation. Current intent can describe an implemented local capability only with honest remaining final qualification. No aspiration is written as shipped behavior.

## Revision2 source closure

### B1, exact real style and physical paragraph context

Add one private optional borrowed field to Metadata, `resplit_styles: Option<[&CT_Styles; 2]>`. Both real production initializers, the comment compatibility closure at comparison.rs:1226 and main comparison at :1365, supply `Some([original.styles.as_ref(), edited.styles.as_ref()])`. These Documents are the actual comparison_input results, after package preparation and before the existing source snapshots. Their styles are pub(crate) Arc<CT_Styles> at document.rs:8439. No style model or package is cloned for this handoff. The initializer in tracked_field_result :21851 copies this borrowed pair, preserving roles. All test-only initializers are inventoried by the exact `Metadata {` search and explicitly choose actual fixture style operands when exercising equivalence, otherwise None and unchanged behavior. There is no public parameter, new Source receipt or borrowed source-frame reference.

Extend SourceSnapshots with `format_paragraphs: Vec<Option<CT_PPr>>` and `format_owners: HashMap<usize, usize>`. A slot is one owned copy of the actual paragraph's properties, including absent state, per already admitted physical paragraph. The map keys are operation-local actual model addresses only. They are never cross-operation identities. A slot is bound only after the existing paragraph source/shell/span admission completes, before its existing control/Field descendants recurse. SourceSnapshots::paragraph at :11118 has both the actual CT_P and its actual source. SourceSnapshots::body :11081 supplies physical owner_paths and roots. Own context for physical p replaces inherited context. Direct inline runs, Fields and inline controls inherit that actual p slot. Block controls inherit no paragraph across intervening table/row/cell ownership. Their actual child p creates its own slot. A block control with direct runs and no actual p has unavailable context and retains prior behavior.

Use the private methods `fn bind_format_paragraph(&mut self, paragraph: &CT_P) -> usize`, `fn inherit_format_owner(&mut self, parent: usize, child: usize)` and `fn format_parent(&self, owner: usize) -> Option<&Option<CT_PPr>>`. Binding/inheritance are value bookkeeping without parsing or fallible admission. Map membership distinguishes proved absent properties from unavailable parent. They run alongside existing owner-path inheritance, never instead of it. Only a physical p creates a new slot. A synthetic Field result wrapper receives an explicit inherited binding from its actual outer Field slot before its SourceSnapshots::paragraph call, and that wrapper must reuse the slot rather than manufacture CT_P::default as the effective parent. Its own ordered run properties still participate as direct properties.

capture_field_occurrence and capture_result_descendants :10822 propagate the bound Field context to actual cached children and the prepared result's wrapper. bind_field_clone :11890 and FieldCloneBinding save/restore the old format-owner binding with occurrence/scope/facts. No address is rebound merely because values or ordinals match. bind_cloned_control_runs :11985 also copies actual run and inline-control context by its already checked original/cloned slot relation, then removes/restores those bindings in the existing reverse unbind operation. Failure cleanup restores both new and old maps before returning the original error. Context from an absent frame is unavailable, not default.

The pure private resolver is `fn resplit_effective_properties(styles: &CT_Styles, paragraph: Option<&CT_PPr>, direct: Option<&CT_RPr>) -> CT_RPr`. It calls the existing style::resolve_run_properties with actual paragraph/direct style IDs, then merges actual paragraph-mark rPr and direct rPr in the exact document.rs:48494 order. It adds no public Document method or second style cascade. None versus explicit empty direct properties stays distinct in the value key even if the returned effective CT_RPr is equal. Default/linked styles and docDefaults use style.rs:1014 unchanged. Actual guard Documents supply their own styles independently, not the producer's original/edited pair.

The slots and borrowed styles have the same operation/frame lifetime as current SourceSnapshots and Metadata. No value is retained after pop. Storage is one CT_PPr option per actual admitted paragraph plus one owner-to-slot entry per participating existing owner. Count it in local peak memory. No per-leaf reader/model/Field cache is introduced. Additional comparison work is a single value walk per candidate and independent guard input, and existing resource admission still bounds the complete actual inputs.

### B2, concrete value profile and independent guard representation

Add private `ResplitValue` and `ResplitAtom` in existing comparison.rs. A value contains an ordered Vec of atoms. A Text atom holds decoded text, exact direct Option<CT_RPr>, resolved effective CT_RPr, the current xml:space/edge policy and source residual facts at the actual scalar interval. Tab and Break are distinct typed atoms with their full modeled payload and the same formatting key. A barrier atom holds its exact existing semantic/source identity and scalar boundary. The types are concrete and used by both producer equality and independent guards today. They expose no trait, generic, global cache, digest equality or Source capability.

Use `fn resplit_run_value(runs: &[CT_R], sources: &[Option<&RunSource>], parent: Option<&CT_PPr>, styles: &CT_Styles, cuts: &[usize], options: &ComparisonOptions) -> Result<Option<ResplitValue>>` and `fn resplit_values_equal(values: [&ResplitValue; 2]) -> bool`. Source existence and cardinality alone do not qualify. Each source must be the existing actual role/owner selection, with its checked slot map and existing residual facts. Missing/unsupported evidence yields None. Errors from actual checked readers remain Err. Strictly plain supported text/tab/break stretches are normalized by adjacent equal FULL formatting/source keys. Only scalar text segmentation disappears. Do not merge across a raw cut, marker, shell boundary, Field/control/drawing owner, empty formatting owner, unknown metadata or unsupported content. Nonempty opaque facts remain barriers or exact source-controlled facts. No raw XML is rewritten.

At direct inline-control comparison, build the values from original owner runs/source vectors before cloning, after actual property/raw/source/model-span admission and the existing necessary Field bindings. Run attribution and validate_raw_attribution keep their current order. For mixed SdtContent, retain every non-run child atom in order and apply the same value rule only inside contiguous actual direct-run stretches. Recursive control/p/Field owners remain separate. Real edit and unavailable proofs use the unchanged publisher. No global coalesced_paragraphs_equal or Field PartialEq weakening is selected.

At tracked_field_result, reuse left_model/right_model and real outer occurrences already prepared at :21778 to :21845. Compute values after both existing per-role SourceSnapshots::paragraph calls and source/lifetime admission. The profiles inherit their actual outer parent slot. A true no-op returns the actual original result interval, keeping fldSimple/fldData or complex shell unchanged. Instruction, form, dirty/locked/legacy, nested Field and graph dispatch remain outside and before this decision. None never becomes an empty fabricated Field.

GuardField gets an optional `resplit_result: Option<ResplitValue>` in addition to existing semantic/graph/flag/nested facts. Store the qualified value during the existing guard graph_owner preparation before its temporary owner drops, rather than adding another cached_result_owner_projection getter. guard_graphs is already enabled at guard_source_body_at and graph_owner :10788 performs this actual preparation. For physical-only results, use the exact physical-run borrow the existing graph walk already makes. Keep all original segment getters/read effects, even when a value is available. GuardField equality compares all existing non-segmentation facts unchanged. If both sides have qualified values, compare those values instead of raw segment-vector segmentation. If neither has one, use the existing segments exactly. One qualified and one unqualified side cannot gain a new equivalence exception. Nested field values use independently captured child occurrences and context. Source-only metadata and graph identity remain separately required.

GuardItem content also duplicates inline-control run segmentation through control_signature and default paragraph_tokens. Do not bypass this by string substitution or mutated source snapshots. Extend project_source_body with a private optional value-normalization input for its Postcondition guard call only. It first executes ALL current source snapshots, empty-property observations, cleanup and legacy signature construction with the actual input and original options. Then a private analysis clone may canonically represent only qualified direct inline-control/plain stretches, using ResplitValue and preserving every other shell/property/token. Build an additional equivalence signature from that value clone with existing postcondition_body, and append the same empty-property-source identities/property markers. This additional value never enters SourceSnapshots, serialization, revision resolution or a producer. Alignment callers use None and remain unchanged.

GuardItem equality requires unchanged property markers, hosts, Field facts and content_metadata, plus compatible qualified effective-context values. Existing content may compare exactly, or the independently built qualified equivalence signatures may compare equal. No qualified effective-context mismatch can be accepted merely because old text-only signatures happen to match. Unsupported owners remain exact legacy atoms in the additional signature. Never discard an actual legacy signature error to make the second view. This is a bounded guard representation, not a second document or output writer.

### B3, actual default textbox route and two concrete projection policies

Source correction to preparation1: default related-story comparison already has a scan/recurse/mask/restore route in compare_story_inner_impl :2800 to :2905. It validates nested host skeletons, extracts actual inner Word story bytes, calls compare_story_inner, then restores the actual hosts. Preserve it. Main normal comparison instead directly calls compare_body :1400 to :1445 and reaches paired_run_replacement. Therefore a related-story-only scan fix cannot close main VML/DrawingML. This distinction requires literal main and related fixtures.

Use the existing qualified paired-host source/interval publisher for the main no-op domain. Give project_paired_textboxes one private enum argument, `TextBoxProjection::IgnoreFormatting` for its current caller and `TextBoxProjection::EquivalentResplit` for the newly admitted default case. These are two concrete current policies, not a feature flag or future hook. Keep the old IgnoreFormatting branch byte-for-byte in policy, including replacing inserted.properties with original properties. EquivalentResplit does not change ComparisonOptions, does not replace edited formatting with original formatting, and enters only for a matched complete actual host pair whose inner ResplitValues and exact outside-shell facts prove no-op. Unsupported/raw foreign/non-equivalent hosts retain the old outer publisher and first-error behavior. Partial typed selections retain the current refusal.

Separate discovery/admission from mutation inside the existing function, so no fallible speculative projected output or partial right-source write is followed by fallback. The admitted host inventory uses its current raw/typed ordinals, actual boundaries, selected compatibility-body association, qualified policy_textbox_intervals paths, actual namespace contexts and metadata/shared-root checks. Gather the existing actual nested models and snapshots once. Determine equivalent values from those same admitted operands. None/non-equivalence before a selected new-domain projection leaves right source, IDs, diagnostics and publications unchanged and resumes the original outer continuation. New-domain admission errors must not be swallowed or relabelled. The bounded characterization below must establish the exact eligibility/error boundary before this mode is approved.

For an admitted EquivalentResplit, retain the complete existing leaf-capture inner compare, temporary-ID set, actual resolve_story_xml_with_leaf_ranges, restore_resolved_leaf_occurrences, held-revision transport checks and actual source/drawing reconciliation. Only AFTER those required reads succeed select the original qualified inner bytes for the no-op publication. Never infer missing After/None as equality. Preserve the existing local used-ID restoration at :24365 and do not rewind unrelated allocator state or publish discarded IDs. The final no-op is still established by actual inserted_xml == original_xml at :23843 before outer records are allocated. Keep the final complete package guard :1761 unchanged. If exact source-root transport prevents byte equality, retain existing publication or refuse under the reviewed boundary. Do not force the no-op flag.

Independent guard_source_body_at already observes host bodies at :9152 with the guard's actual Document/source and recursive qualified nested guards. For default-formatting admitted hosts, construct its existing inspection clone lazily when observing writes, after all source/graph/metadata reads, rather than limiting construction to ignore_formatting. Clear only the corresponding host payload in the value clone, and require the independently captured GuardHost bodies and complete outside-shell facts in equality. Extend typed-host outside facts to cover the complete actual selected source with only the proved inner intervals omitted. Current typed outside handling keeps only textbox shell plus drawing signature, whose raw_xml omission is not enough for this default equivalence. Keep qualified actual relationships and namespaces separately, and preserve all raw siblings, geometry and opaque attrs. The old ignore-formatting representation remains separately attributed and does not broaden to erase default facts. No arbitrary raw byte search or same-text pairing is permitted.

### B4, exact read/error order and characterization boundary

The operation order is existing comparison_input/staged package preparation, actual owner discovery and source snapshots, existing control/form/instruction/raw/Field/namespace/resource admission, pure value eligibility, then either unchanged continuation or the admitted owner operation, then independent complete package destination guards and final staged publication. The new value view has no authority to move any reader before/after its original operand, suppress a first error or substitute a previous reader result. Default textbox projection creates new admitted inner work, so it is recorded explicitly, not labelled an existing baseline count or optimization win.

Ignore-formatting paired-host mode must retain its full actual per-group source_content_model and resolved-leaf reads. The no-op decision in that mode stays AFTER restoration. Native characterization must observe actual calls/owners/paths and failure ordering before selecting an exact instrumentation-free product diff. This uncertainty concerns concrete branch reachability and first-error/read work under existing source, not the truth of a fabricated bug. The proposed protocol below is the remaining pre-approval fact gate. It does not authorize executing it or adding test hooks now.

## Required bounded characterization before approval

See PROPOSED-CHARACTERIZATION.md in this private packet. It defines a fresh independent source-only proposal phase before any actual Source/Cargo grant. No executable carrier exists in this packet. The proposed source hooks must be independently reviewed and whole-invertible, test-only, existing-tape observations with no extra Field getter/read/preparation. The native actual results are currently UNOBSERVED.

1. Establish main versus related source routing for all five literal owner fixtures at default/Run/Word/Character and ignore_formatting, using actual callsite/source/role/parent ranges, public return and revision/XML outputs. This resolves which legacy path needs the selected no-op value boundary, without claiming a donor RED.
2. Observe actual current cached-result owner preparation, physical-run access and mandatory guard/leaf reads. Check the proposed value capture reuses the existing prepared operand and does not add a getter. No source-summary counter or isolated observer read earns real reader-budget credit.
3. Preserve wrong-role/source, opaque/foreign/malformed, first-failing and late-reader failures on equal visible text. Record exactly where the new finite default-host domain may be admitted without probing a previously opaque unsupported owner. If that admission cannot be established from existing checked operands, revise the private contract rather than silently changing raw/error policy.
4. Use same style ID with changed defaults, paragraph mark and linked character style. Compare actual effective resolver outputs from the real parent, not a synthetic paragraph. This validates input construction, not a new cascade.

This revision closes concrete source-level B1/B2 and selects a bounded B3/B4 mechanism plus the exact factual qualification required before approval. No acceptance is reduced and no product implementation, contract approval, independent review, current RED/GREEN or provider completion is claimed. Root owns any future shared adoption and grants.


## Revision3, current canonical owner and guard handoff, 2026-11-25

This normal `/design --draft` continuation is the current canonical drafting account, not a second plan or an approval. Preserve all217 prior lines except the explicit current-readiness label above. The prior clean bounded report F-X384-current-contract-pass-1 remains historical source assessment. It explicitly leaves branch/read/error/context characterization unobserved, and is not whole-contract approval. All A384-1 through A384-12 remain binding. The old private-packet wording and unspecified FACTS/PROPOSED-CHARACTERIZATION pointers are superseded for future ordinary work by the complete in-plan matrix and handoff below. Historical Q233/Q234/Q235/Q244/Q249/Q254 records are preserved. Their old loaders, controllers and process/permission work are not a prerequisite mechanism to be resumed or executed by this story.

### Current source correspondence and dependency disposition

The historical source account was recorded at canonical HEADc24bd43c80cec1aecbaf500c570fb94f4658e55b, with its file hashes in the existing F384 progress handover. The bounded ordinary-callable and provider-state refresh atd635a1b9 does not revalidate untouched historical rows or the unresolved design protocol. Citations below refer to canonical files, not a retired worker, private prototype or installed candidate. Native comparison remains the only product implementation file proposed here. Ordinary source reads establish callables and ordering, not current semantic RED/GREEN or exact reader counts.

| Retained route | Current concrete callable or value owner | Required adaptation |
| --- | --- | --- |
| Public real inputs | comparison.rs Metadata:701 and production initializers:1228/:1367 | Borrow each actual prepared input Document's CT_Styles, preserving role0/role1. No authored or original-only styles substitution |
| Source owner context | SourceSnapshots:10363, capture_field_occurrence:10440, graph_owner:10790, capture_result_descendants:10824, paragraph source capture around11118 | Bind physical paragraph formatting after existing source qualification and before descending. An inherited slot is reused by synthetic results, never CT_P::default as an effective parent |
| Clone handoff | FieldCloneBinding:11884, bind_field_clone:11893, bind_cloned_control_runs:11987, unbind:12031 | Save, propagate and restore context together with the existing actual owner relation. No numeric run ordinal or equality alone creates a source relation |
| Inline controls | compare_control_from_xml:19627 and compare_control_runs_with_options:20174 | Use actual both-side run sources, raw cuts, control property admission and real clone bindings. Compare original runs before clone addresses become relevant |
| Complex and Simple result | compare_field_xml:20916, prepared_field_result_owner:21923, tracked_field_result:21968 | Keep form/instruction/shell dispatch. Reuse both actual prepared models, outer role/story occurrences, and the two real result SourceSnapshots::paragraph calls |
| VML and DrawingML main host | paired_run_replacement:30104 returns Result<(String, Option<(Range<usize>, i32)>)>, and project_paired_textboxes:30439 retains eight operands and Result<bool> | Preserve the current operation under ignore_formatting at :30142 and its call at :30152. The proposed qualified EquivalentResplit default route is unimplemented and must not flip public ignore flags |
| Related-story hosts | compare_story_inner_impl current qualified scan/recurse/mask/restore branch | Preserve this distinct current route and its own actual owner roots. Do not count a related-story pass as main-host coverage |
| Independent package guards | GuardField:8883, GuardItem:8936, GuardHost:8956, GuardProjection:8966, guard_source_body_at:9434, project_source_body:9884 | Capture independent guard values from each actual guard Document and source, not from the comparison producer's decision or analysis clone |
| Effective policy | document.rs:50618/:50628, shared cascade :50636 to :50655, and style.rs:1014 to :1053 | Existing defaults/style chain, paragraph-mark rPr, then direct rPr. Keep absent versus explicit direct-empty independently |

Formal Depends on remains none, matching CURRENT/BACKLOG/HLD14. F279b/F291 are completed preservation contracts. F294 is integrated reviewed source4d039454, not a new absent public provider. F386 is integrated reviewed sourcec408eebe and supplies the current three-state property policy, not a new status completion by this draft. F385 is reviewed and locally integrated at696cad49, F387 remains pending with a draft design, and F388 is completed and integrated at9d6c70db. Reconcile F388's actual committed callable/leaf transport at claim rather than replacing comparison.rs from this generation. Reviewed provider source does not imply formal provider completion or final acceptance. No source writer or compiler lease follows this design work.

A real text replacement and existing supported direct bold/italic change remain mandatory positive companions on all five owner routes. Existing whole-host revisions can satisfy a real textbox edit only when both exact public destinations and original shell/graph policy pass. This story does not promise a new inner-only textbox revision shape. Unsupported additional formatting tracking belongs to the actual F387 decision, not a healthy no-op. If a required fixture actually needs F385 or F387 instead of the existing supported path, preserve the reached error, return that exact required producer seam to INT and obtain formal dependency reconciliation before approval/claim. Do not silently drop that fixture, mark those providers done or add a speculative stack edge. This is a remaining fixture/provider proof gate, not an invented source regression.

### Concrete formatting ownership and lifetime

The B1 Metadata styles pair is borrowed only while the two actual comparison_input Documents remain immutably available. Drop Metadata/frames before replacing any owning staged Document. The third production initializer at tracked_field_result:22041 copies the same role-bound styles pair while its local options borrow lives. Every test initializer must explicitly choose actual fixture styles or None. None means no new equivalence decision, not empty default styles. Current initializer census is three production plus seven test constructions, with the literal `Metadata {` search required again at claim after concurrent integrations.

Only a real physical CT_P admitted by the existing paragraph/source routine creates a new format_paragraphs slot. The format_owners map's presence differentiates actual absent CT_PPr from unavailable ancestry. Call resplit_run_value only after the map returns Some, then flatten that proved property option for its parent operand. Physical table/cell/block-control boundaries never inherit a previous paragraph. Inline run/control/Field descendants inherit the admitted actual paragraph. The original Field slot explicitly binds its actual prepared synthetic result paragraph before that routine descends, so an existing binding prevents a fabricated default-parent slot. Actual nested physical p supersedes inherited context.

Extend the existing FieldCloneBinding with saved prior format-owner membership. The same reverse cleanup records may restore a cloned run/control context with no Field occurrence/scope/facts changes, and restore cloned Field context beside those existing values. First perform existing cardinality/kind/source-owner checks. Only then copy a slot from the exact checked original/cloned relation, before recursively binding its admitted children. On error, unbind all completed bindings in reverse using the existing caller cleanup. Preserve the existing first error and frame pop ordering. No new global registry, model address retained after borrow, strong model snapshot, reader cache or Source permission is introduced.

The B1 resolver remains private and concrete: resplit_effective_properties(styles:&CT_Styles, paragraph:Option<&CT_PPr>, direct:Option<&CT_RPr>)->CT_RPr. Reuse style::resolve_run_properties at style.rs:1014 to :1053, then the actual existing merge_from calls in document.rs:50647 to :50654 within the shared cascade at :50636 to :50655. Do not replace that order with a guessed style ID comparison. The value key retains direct Option equality and source residual/context separately from the resulting effective value. Different style graphs are compared by actual resolved values while opaque/explicit/source distinctions remain barriers.

### Concrete value and guard output representation

B2's private ResplitValue/ResplitAtom are owned operation-local value data, never a certificate reusable for another owner. Each qualified stretch retains exact direct properties, actual effective properties, typed Text/tab/break semantics and actual compatible source-root/context facts. Each unsupported scalar/raw/marker/Field/control/drawing boundary remains an ordered barrier. Only Text segmentation within one qualified contiguous stretch disappears. Empty formatted text is not discarded. Scalars are Unicode scalar positions, not byte offsets or grapheme clusters. Actual physical ranges and checked transport remain separate from those scalar comparisons.

Use the B2 resplit_run_value signature and Result<Option<ResplitValue>> exactly. None retains the old checked continuation. Err is the actual existing checked-reader error and is never swallowed as equivalence unavailable. Both fully qualified values must compare equal for the new exception. Source existence, matching decoded values, matching part names or a model pointer is insufficient. No new Raw XML reader, global leaf scanner, source-normalization serializer or per-Field preparation getter is selected.

Make the independent GuardItem optional view concrete with two private substantive records in comparison.rs:

```rust
struct GuardResplit {
    content: String,
    values: Vec<ResplitValue>,
}

struct SourceBodyProjectionItem {
    content: String,
    property_markers: GuardPropertyMarkers,
    resplit: Option<GuardResplit>,
}
```

These records hold the old signature plus a separately qualified view and its actual typed keys. They are not forwarding wrappers, public APIs or new framework layers. Replace only project_source_body's private output with Result<Vec<SourceBodyProjectionItem>> and add its final operand `resplit: Option<(&CT_Styles, &SourceSnapshots)>`. Preserve its first five existing operands. Its actual production guard call at :9538 passes the independently qualified guard styles/snapshots. The two Alignment calls at :9738/:9754 and the two current tests at :28763/:28791 pass None and select their same content/property fields. No generic lifetime parameter, trait or model-field API is added.

Inside the existing project_source_body, perform every original source snapshot, empty-property observation, graph normalization and old signature/error first. Reuse those actual local empty-property-source identities when constructing any optional signature, not another parser invocation. The optional path has one private analysis clone, coalesces only the already qualified direct-run stretches, uses postcondition_body on it and appends the same existing source identities/property markers. Its GuardResplit.values retains the independently computed effective/source keys in actual owner order, preventing an equal text-only signature from hiding a context change. That analysis clone is not emitted, attached, resolved, saved or installed. Unsupported owners remain exact old signature atoms. No new result may erase an original signature error.

GuardItem adds only the optional GuardResplit. Its equality still requires exact property markers, hosts, Field facts and content_metadata. When both optional views exist, their typed values must agree even if the legacy content strings match. Content equality can be legacy exact equality or the independently qualified optional content equality. With only one qualified view there is no new exception. With neither, legacy exact behavior remains. Original field_observations stay out of equality as today, not a new source key.

GuardField's optional resplit_result is captured during graph_owner's already existing actual preparation before that temporary CT_P drops. Reuse its returned model and real physical-run fallback, preserving all earlier segment getters/graph reads and recursively captured fields. Replace only the segmentation component when both independently qualified result values exist. Form/instruction/cache/dirty/locked/legacy/nested/graph facts remain exact. A single qualified side cannot make the unqualified side equal. No additional cached_result_owner_projection call or retained temporary paragraph is authorized to obtain a convenient result.

These private output changes require exact caller/inverse proof and source/type/borrow feasibility assessment before implementation. They concretize the existing B2 return custody rather than claim it already compiles. No lint suppression or public facade is selected to conceal an implementation contradiction.

### Default textbox admission and old error policy

The proposed B3 private TextBoxProjection argument extends the existing project_paired_textboxes signature at comparison.rs:30439. All eight existing operands and Result<bool> remain, with the proposed new final enum operand. The current call at :30152 is inside ignore_formatting at :30142 and has no policy enum operand. Under the proposal that call supplies IgnoreFormatting. The proposed default path at the same paired_run_replacement publisher at :30104 supplies EquivalentResplit only when actual matched complete raw/typed host sources and outside-shell correspondence already qualify. This default path and policy enum remain unimplemented. It never changes inserted.properties to original formatting. IgnoreFormatting remains the old policy, including all its mandatory readers and leaf restoration. Guard host comparison uses its actual independent Document, physical part and source, including qualified relationships/geometry and all bytes outside actual txbxContent intervals.

Retain source discovery/admission as a read-only stage and do not mutate right RunSource, inserted model, IDs, diagnostics or leaf publications until the new-domain decision is selected. Real unknown/unproved hosts continue into the old outer path. A new checked error in the positively admitted domain remains Err at its explicit stage. Do not probe an otherwise opaque unsupported owner to manufacture that admission. The exact boundary between these conditions is one of the existing unperformed B3/B4 factual obligations below, not a discretionary permission to catch-and-retry or to accept a convenient fixture.

For a selected equivalent pair, finish the existing real nested comparison, temporary-ID/Accept/Ids transport, leaf restoration, held-revision checks and drawing reconciliation before substituting the original proved inner bytes. Preserve allocator used-ID restoration only for its real local attempt, and do not publish discarded IDs. The successful outer faithful-publisher equality establishes the no-op and zero new revision IDs. Keep whole-drawing fallback for actual real edits under its original policy. Existing final Accept and Reject guards remain independent and receive no producer Boolean, receipt or cached model from this decision.

F388 is already integrated. Preserve paired_run_replacement's current Result<(String, Option<(Range<usize>, i32)>)> return at comparison.rs:30104 to :30113 when adapting this policy, without dropping its real deleted publication or New/period/later-owner records. Do not broaden revision.rs guards to satisfy split equality. Ordinary public no-observer and source-qualified nonempty observer behavior remains the integrated provider's contract, not a new F384 capability.

### Complete in-plan discrimination matrix

Use existing comparison.rs tests, existing regression_test.rs, an existing separate Python comparison carrier and existing CLI integration carrier. No new product/test binary, file, module or fixture framework is selected. The original C09/C15 literals and their verified donor identities remain. Source-code construction is local evidence, never an external native producer claim.

| Row | Actual source/operation | Required distinction and proving criteria |
| --- | --- | --- |
| E1 | Original verified inline control and separately VML/DML/Complex/Simple result, one versus three equal bold runs | Default and explicit Run, Word and Character each have actual zero revisions and exact original member/source bytes. A1/A2 |
| E2 | Same five pairs with a real word replacement and supported direct bold/italic edit | Actual revisions, independent accepted edited/rejected original text/format/graph and untouched neighbors. A3 |
| E3 | Same style ID but different real defaults, paragraph style, paragraph-mark rPr or linked character style | Actual effective value differs or agrees as specified, direct None/empty/opaque facts still independent. A4 |
| E4 | Two equal-text physical siblings, nested control, main versus header/footer/note textbox, repeated field/host and wrong part relationship | Only the admitted paired owner changes or qualifies, no ordinal/text/rId substitution. A5 |
| E5 | Complex shared begin/separate/end, nested result, Simple fldData absent/one/ambiguous, instruction/form/dirty/locked/legacy variation | Equal only inside admitted unchanged result domain. Existing conversion/refusal and complete shell ownership remain. A6 |
| E6 | VML/DML inline/anchor/AlternateContent with actual geometry/root/raw and qualified lookalikes | Exact outer shell/graph, unsupported/foreign/partial selection has its original policy, no default ignore flip. A5/A7 |
| E7 | xml:space edges, empty formatted text, tabs/breaks, escaped Unicode/reference forms, opaque t/r/rPr metadata, marker/comment/PI/raw cuts | Only pure compatible scalar segmentation disappears, all barriers/lexical metadata preserved. A7 |
| E8 | Each relevant ignore and supported combination, ignored textbox story, default versus explicit Run, Field inner formatting=false | Old option defaults/source bias remain and no route is enabled by changing options. A8 |
| E9 | Wrong/missing/stale role/scope/frame plus actual early and later existing checked errors | Exact old first cause and whole original/edited package/held/current state untouched. No fake Source or fault flag. A9 |
| E10 | Every positive real edit through pending save/reopen, both independently resolved saves/reopens and compare again | Expected destinations, true empty revision collection on subsequent comparison, repeat resolution observed separately. A10 |
| E11 | Same actual required leaf/Field reader calls and source-parent correspondence along no-op/edit/refusal | C19/F294 old reads retained, added value/default-host work disclosed, no batching/elision/cache permission. A11 |

The five surfaces and three granularities remain a required denominator, not samples replaceable by ordinary paragraphs. The matrix is risk-based within each axis, without demanding every Cartesian combination. Keep all original mutants plus effective-context mismatch under equal legacy content, wrong synthetic parent, guard-only segmentation mismatch, no-op before required late read and accidental IgnoreFormatting routing. Each claimed mutant must compile and fail its named semantic assertion, with exact restore. Equal diagnostics never supplies a zero-revision result.

### Evidence and unresolved closure boundary

No new user-facing product choice is answered by inference in this continuation. The intended rule remains proved owner-local effective/direct/source equivalence, unchanged bytes on no-op, existing tracked policy on real edits and original refusals outside admission. Concrete source/type/caller and runtime feasibility still need independent complete assessment. The following are evidence/producer prerequisites, not newly allocated finding IDs:

1. On ordinary current canonical inputs, prove the main and related routing, actual effective parent and both independent guards for all five literal fixtures. Current source establishes the named entry points, not their actual reached body/first error for every fixture.
2. Prove the exact actual prepared Field result is reused, synthetic inheritance survives real clone/unbind/drop and B2's optional guard representation preserves every old reader/first-error boundary. Type/borrow/storage effects are uncompiled design work.
3. Prove B3's actual default-host positive admission versus unavailable/old-error boundary without speculative mutation, suppressed errors or opaque-source widening. Required valid positives may not be downgraded to unsupported merely because this new mechanism is difficult.
4. Establish required A3/A10 provider use from actual fixture/source outcomes. A genuine missing F385/F387 capability requires INT dependency decision before approval/claim. The formal none field is not proof that those capabilities exist.

Use ordinary existing-carrier public regressions and current-source citations for these facts after explicit authorization. Any needed bounded test-only observations must be a separately reviewed current-source proposal. No old loader/bootstrap/controller/probe/process work, executable dependency, hidden getter or stopped investigation is authorized. All old unperformed characterization remains unperformed history. There is no Source lease, claim, Cargo/runtime, approval, LOCAL/provider completion or global/status change here. Final actual Native/Python/CLI/Word/schema/49/seven-sample/F286/CI/SemVer/F321/full verification/sprint gates remain pending under WORKFLOW, with external oracle campaigns once at the final integrated union.

### Current drafting checklist

- [x] Reconcile sole draft/current status and source call correspondence, five owner denominator, current provider states and planned concurrent same-file integration.
- [x] Specify concrete physical/effective context, clone cleanup, pure value and independent guard output custody without a new public API.
- [x] Preserve all original criteria, real-edit/destination/lifecycle/reader obligations, complete in-plan matrix, HLD5 and risk routing.
- [ ] Execute the separately authorized missing ordinary source-bound characterization and settle any actual producer/dependency contradiction with INT.
- [ ] Obtain genuinely independent complete contract closure, including the new private caller/output choices. This author must not review or approve it.
- [ ] After actual approval/claim/provider ancestry, run the normal genuine RED/fixed GREEN, sensitivity, full microscope, HLD/scoped/prepare/integrate workflow. No current result is claimed.
