# F-X405, Preserve current Body ownership through empty nested template results

**Status**: approved
**Sprint**: S96.1
**Size**: M
**Depends on**: F-X329, F-X331, F-X372
**Test gate**: regression
**Registration**: Q-S961-INT-1308, d3c06523
**Authoring checkpoint**: 7d52b37cc07e02128ebcf7ba2a9e785a83a20e80, 2026-11-29

## Problem

A nonempty outer template iteration can import successfully and then lose every selected Item during recursive replay of an empty inner array. The caller still invokes the nonempty general Body extractor. Its first-item guard returns `document fragment main body is empty`, although this is a genuinely generated zero result. Evaluation's initial `copy.is_empty()` guard cannot detect this later state. Current call sites are `template.rs:2018-2057,2093-2118`, and the two general guards are `document.rs:17254,17313`. The actual minimal scoped regression reached this semantic frontier after admission, with held model/package assertions passing. This observation does not prove every byte path fails or make every zero-item document an empty template result.

A second real discriminator successfully renders S2 with count1, correct empty/empty/b1 paragraphs and actual section geometry, but loses the qualified Body attribute B while retaining document-root R. Current `CT_Body` has only content and sect_pr at lower `document.rs:14532-14539`, its writer emits a bare opening at15128. This provider owns the complete current empty-result boundary and shared current Body metadata foundation. It is not partial completion of whole F352. Draft readiness is limited by the precise current callable/context and census gaps below.

## Spec reference

- `docs/hld/03-architecture.md`, "Owned publication and causal paths" and "The dependency rule": real current owners, staging, Source lifetime and crate boundaries.
- `docs/hld/04-opc-and-packaging.md`, "Producer read and writer authority" and "Checked Word operation source ownership": opaque custody, effective namespace scope, error/work and publication boundaries.
- `docs/hld/10-bindings-spec.md`, "Native Word facade stability": the existing native render methods, current model equality and cache/current-owner policy.
- `docs/hld/12-testing-strategy.md`, "Test taxonomy" and "The hash harness": one regression gate and genuine LOCAL versus integrated riders.
- `docs/hld/14-development-backlog.md`, "F-X405, Preserve current Body ownership through empty nested template results", including the entire inherited Q460/Q492/Q493/Q497/Q504 and Q517/Q520 component.
- Sole F352 plan, "Qualified Body metadata loss", "Q460 shared current Body repair selection", "Finite glossary owner handoff", Q492/Q493/Q497/Q504 selected contracts, owner-boundary amendment and "Adopted current provider ownership". Sole F362 plan, "Selected genuine current Body context contract" and "Selected current Body internal record route". These inherited requirements remain normative. A historical proposed callable or private result in them is not current availability.

## Approach

### Inherited selections, verbatim

The following selected paragraphs transfer from the sole F352 plan without relaxing their compatibility or accounting cost. The earlier nine-file metadata scope is extended only by F405's existing template.rs empty-result caller and tests, as inventoried below. References to prospective storage or folds describe work to earn, not existing implementation.

Select finite actual main-document w:body capture. Add prospective `#[doc(hidden)] pub root_attributes: Option<Vec<u8>>` to CT_Body. The representation is the existing opaque attribute record, extended for this owner to retain actual local namespace declarations even when no nonnamespace attribute exists. None means no captured main Body metadata. New/default/root-unavailable/body-like-wrapper callers use None. Actual current Body clones and rich merge-record construction preserve their actual owner record. Do not transplant main Body metadata onto docPartBody or txbxContent wrappers. Existing wrapper/source behavior is retained and tested. No generalized body-like-root feature or drawing product edit is selected.

This is explicitly source-breaking for exhaustive downstream Rust literals and patterns. doc(hidden) does not make it private or compatibility-neutral. Migrate every actual workspace construction/pattern in the supporting inventory, retain complete compare/swap/rollback state and document downstream `root_attributes: None` or actual-owner propagation. Final three-host SemVer union and F321 must include this public source break before version selection. No version or release action is authorized here.

Select the existing opaque-root capture interpretation and validation policy at this newly represented Body opening. Decode and resolve captured qualified attributes, reject duplicate expanded names and preserve actual required/local namespace meaning. Apply it only to the actual Start/Empty main-document Body metadata being modeled, not to unrelated imported descendants or wrapper roots. This deliberately adds a possible opening error boundary where those Body attributes were previously ignored. Do not silently swallow Err as None or substitute guessed raw fallback. Record exact errors and ordering on real previously accepted malformed/duplicate attribute controls before claiming compatibility. Successful ordinary Start/Empty, declaration-only, aliased/foreign/default, escaped-value, xml/unqualified and QName-valued controls must preserve expanded identity across full/frame/model Source/per-item/standalone/save-reopen paths. Final API/HLD disclosure must state this boundary. This selection is preservation plus a named root-capture interpretation, not a general imported-XML validation project.

The actual physical Body capture must contribute its exact escaped attribute/framing/local declaration bytes to the existing producer-specific admission census before allocation. Reuse existing sizing/pooling work in that same traversal. Declaration-only records cannot be charged zero. Add no extra input scan, Field/raw owner, allowance, quota, grant, renewed association or generated Original enrollment. Debug clone records actual copied metadata bytes. Full/frame/standalone/per-item writers use the same actual current owner and namespace merge policy, with real scope restoration and unchanged child/section order. Native equality, opening-proof/cache eligibility and readback commit/rollback include that actual field. Equal bytes never renew provenance.

Adopt INT remediation: specify simultaneous numeric folds for every genuinely reached capture and derive their physical dispatch from the existing actual typed DrawingML anchor and text-box Body traversal. Preserve one existing input census traversal, staged exact per-output demand, pooled facts, explicit default absence, value-only deferral, old constructor/resource/error paths and no successful unaccounted closure. Do not infer capture owners from Word-looking names, substitute weighted depth for byte accounting, renew allowance per child, introduce a post-allocation check, late budget or second input scan. Exact storage, nesting, attempted/final capture multiplicity and shared real producer predicates require independent finite assessment before Q493 code. Any required wider existing-file or persistent metadata change must be explicitly specified and selected first.

Only NEW in-memory known-QName attribute VALUE interpretation needed by this new fold may be deferred at its exact primitive site, following Q492's staged mechanism. No new strict name UTF-8 interpretation is introduced: the raw policy uses qualified_name_prefix with its existing Option/.ok behavior, unlike the Body attribute record policy. A name failure is not assumed to imply a late raw-closure Err. Namespace/event/attribute-iterator/pool/arithmetic/admission/resource errors remain real and propagate. No broad catch or string classifier is allowed. A deferred new closure fold contributes no new closure demand/facts, continues the complete OLD walk, and the actual mandatory raw closure helper must report its own error before producing a namespace-closed Vec. Existing old owners still execute their own checks on those events, so an old reached error is never swallowed as a new deferral.

### One bounded template result boundary

Keep `package_authoritative_body_fragment` and `package_authoritative_body_source` nonempty-only, with their existing flags, destination namespace scope, selectors, section disposition and errors. Add the already selected private template-local forms in existing Native document.rs, not public APIs:

```rust
fn package_template_body_fragment(
    xml: &[u8],
    generated_body: std::ops::Range<usize>,
    generated_payload: std::ops::Range<usize>,
    retained_contribution: bool,
) -> Result<Option<Vec<u8>>>;

fn package_template_body_source(
    operation: &mut rdocx_oxml::document::ScopedWordOperation<'_>,
    source: &rdocx_oxml::document::ScopedWordSource,
    generated_body: std::ops::Range<usize>,
    generated_payload: std::ops::Range<usize>,
    retained_contribution: bool,
) -> Result<Option<rdocx_oxml::document::ScopedWordSource>>;
```

These are proposed signatures from Q517/Q520, completed by the explicit retained-contribution operand selected in the current-source closure below. Neither exists on this checkpoint. Both retain actual owner scan, direct-Item selection and all earlier errors. For actual selected nonempty Items, return Some with the unchanged general copy/namespace behavior. Return None only for an exact generated physical main Body association whose actual payload and retained contribution are witnessed zero after successful import, correspondence validation, recursive replay, splice, wrapper composition and existing scans. A missing owner, unknown geometry, failed parse/copy, nonzero retained contribution or filtered Item is never evidence for None. No empty ScopedWordSource is constructed. For a qualified nonzero no-element gap, return Some with the complete actual lexical gap bytes or existing same-operation source composition, preserving its incurred work and errors.

`TemplateProgram` at template.rs40 currently has no generated-payload association. Extend that existing struct with the already selected private optional physical Body/payload geometry and actual physical-Body eligibility. The three current initializer sites are physical-owner inventory at Native document20783, block-control grammar at20816 and table-row grammar at20946. All three initialize the generated association to None. Only the actual successful Body fragment factories at55955/55985 may subsequently attach Some, using its literal generated-wrapper length and closed-payload length after its old closure/compose/inventory/unique-program checks. Table-row/block-control roles remain ineligible, even when StoryId is Body. Fresh package inventory stays None. Clone copies only actual owned geometry, never a new association. No byte/header equality, pointer, story name or text inference supplies association.

Keep TemplateReplay's actual scoped/unscoped distinction and real Source ownership. Current enum variants at template1674 contain only Source or Vec and cannot store the proposed extra facts unchanged. The proposed exact representation and constructor/pattern migration for optional retained-contribution/output-length facts is specified in the current-source closure below. It is not an existing helper or compiled carrier. The closed representation must transport these facts through every existing construction/fold/splice site with checked geometry. Item append is positive even for text-empty, opaque, reference-only or section-bearing content. Nonzero gaps and Some copies are positive. A None copy appends nothing. Required-cell repairs, rows, unknown aliases and unproved transformations stay conservative and execute the old extractor/error policy. Snapshot output length and retained facts before moving raw output. On successful splice, rebase only actual intersections of known payload with prefix/output/suffix. Uncertain association cannot authorize None. No dummy paragraph, speculative render pass or whole-text flattening is selected.

Q520 uses a bounded numeric observation in the existing physical Body/direct-Item scan. No second Reader, event tape or lexical validator is introduced. Any actual Start or Empty event, including direct sectPr before filtering, blocks gap eligibility. Text/CData perform their old decoding and Field handling first, then allow only XML S (space, tab, LF, CR). GeneralRef executes old resolution/push before the selected numeric-character-reference XML-S check. Unknown, invalid or non-S content blocks the new gap branch without replacing an earlier old error. Comments and PI use the already selected parser-yielded policy A. This intentionally retains that parser's tolerated miscellaneous lexical forms, not complete XML lexical validation. Decl, DocType, interior End, wrong owner and uncovered payload ranges cannot qualify. Preserve lexical bytes without trim or regeneration.

### Current Body storage, capture, writer and context

Add only the selected hidden public storage field to existing CT_Body:

```rust
#[doc(hidden)]
pub root_attributes: Option<Vec<u8>>,
```

This is the existing internal opaque attribute-record representation, not a literal source transcript. None means no captured main Body metadata. Some, including redundant or declaration-only presence, is meaningful current metadata. `new`/`Default` retain their current letter-section behavior and use None. Default/standalone root-unavailable Body and docPartBody/txbxContent wrapper readers use None. Genuine natural main-document Start and Empty paths capture their actual opening, preserving Empty's existing default-letter result. Complete the old child/body constructor before installing the pending record. No root-capture Err becomes None.

Reuse the substantive existing root-attribute plan, merge and scope machinery. Actual current signatures are `capture_root_attribute_record(&BytesStart<'_>, &[String]) -> Result<Option<Vec<u8>>>` at text1156 and `push_root_attribute_record(&mut BytesStart<'_>, &[u8], Option<(&str,&str)>, XmlWriteRole) -> Result<()>` at1227. Current RootAttributePlan ignores declarations for their own sake at1065, so it is not sufficient unchanged for the selected declaration-only Body policy. The Body specialization must retain local declarations and effective inherited bindings while preserving namespace/event/name/value/error policy and preallocation demand. Main-document Start currently passes only prefixes/local owner bindings into the child reader at lower document15409-15433, Empty currently uses CT_Body::new at15458. Neither captures Body attributes today.

Full and frame document writers, standalone Body, item writers, rich merge assembly, current equality/cache proofs and commit/rollback must use actual current Body metadata. Frame omission of children and existing final sectPr order remain unchanged. Do not graft old document/body bytes. Replacement, deletion, redundant Some, equal-but-separately-owned storage and malformed current records must affect current interpretation independently of unchanged Field state. Debug Clone must account actual copied metadata bytes. Native frame swaps and proved-document matching must include this field, not merely compile after adding `..`.

Wrapper-independent shared child/section writing must serve glossary publication. `glossary.rs:2061-2072` currently strips exactly `<w:body>` and uses content offset8. A public CT_DocPart.body assignment may contain a genuine main Body clone with Some. Preserve actual docPartBody wrapper/source metadata authority and copy current assigned children/section through the substantive shared core. Do not transplant main Body attrs onto the wrapper, add a temporary cloned Body, or retain fixed-offset/bare-prefix assumptions. The raw namespace closure of genuine assigned children must use the actual effective input context and satisfy Q493, including the previously failed glossary reopen.

The adopted F362 contextual Body direction remains an operand to provide, not an available callable: no `ParagraphStartContext` exists in current lower text.rs and Body has no root_start method. Current private `push_root_attribute_record_in` and `merge_root_attributes` each take five inputs, not the selected future six-input explicit contextual core. The current-source closure below selects the exact existing-file/private callable shape, optional borrowed parent context, root/Body omission policy, lifetimes and preparation owner. These are proposed methods, not current availability. Keep context fields private, real caller-owned binding/frame/opening lifetimes and Some-versus-None frame policy. The provider must not depend on F362's unimplemented terminal or invent a public context API. F362 continues to own text-terminal optimization and its separate LOCAL.

### First-error and accounting contract

All old whole-source admission, parser, namespace, attribute-iterator, pooling, arithmetic, model/resource, Source membership/map/currentness, registration, copy, repeat, finish and publication errors remain real. Wrapper composition before extraction stays performed and paid even when extraction later yields None. Avoided work alone may avoid its charge. No scalar credit, refund, renewed per-child allowance, source re-input, changed quota, guessed model owner, generated Original enrollment or public Source operation is selected.

Q492 requires mandatory Body root interpretation at the actual Start/Empty opening after old whole-source/admission checks, retaining earlier reached constructor/resource errors. Only the already selected new sizing interpretation may defer at its exact value/name primitive. The actual mandatory RootAttributePlan must still fail before emission/installation. No broad catch, message classifier, stored fake failure, or successful unaccounted closure is allowed. Preserve all six existing root-versus-later-error priority rows and add good-root/bad-Body controls.

Q493/Q504 require exact escaped Body attribute/framing/local-declaration demand before allocation in the existing producer-specific census, actual pooled namespace facts including explicit default absence, and simultaneous numeric folds for every genuinely overlapping attempted/final typed capture. Physical dispatch must be shared with the real DrawingML anchor/text-box Body traversal. Genuine nested typed capture can overlap an outer raw SDT capture, and main-paragraph DrawingML can reach a text-box Body without an outer SDT. Weighted depth, Word-looking lexical names, postallocation checks, separate input scans or renewed child budgets do not satisfy this. New known-QName VALUE interpretation alone may defer at its primitive, old walks continue, and actual mandatory namespace closure retains its own error. This is required LOCAL before any provider completion.

Q497 replaces only unconditional first-Body-declaration rejection in `unsafe_serializer_namespace_prefix` with ordered classification of every actual Body declaration using existing `canonical_serializer_namespace`. Custom and Body-default declarations are preserved and may pass this guard. A canonical-prefix binding to a different URI remains rejected. Preserve the existing root loop/default scan and nested-owner checks. Reuse the same helper at setter, flush, plain-local-edit diagnostics and unsavable computation. The separate producer_source_blocks optimization restriction remains conservative. Count the real pass width/cardinality and temporary prefix allocations. Namespace-safe is not general savability or Source authority.

### Exact existing-file migration inventory

Static `rg 'CT_Body\s*\{' crates --glob '*.rs'` was inspected, distinguishing function return signatures, type/impl declarations, struct-update construction and exhaustive patterns. No actual initializer/pattern outside crates was found. Pins below bind the inventory. At implementation, rerun on the actual worker Base and disclose deltas before widening scope.

| Existing file | Current affected locations and treatment |
|---|---|
| crates/rdocx-oxml/src/document.rs |14532 field,14541 debug Clone,14556 new,15101 parsed Body,14843-14902 root-unavailable readers,15409/15458 actual main Start/Empty,15117 write_marked and15631 document call. Existing test literals24896,24916,28167,28219,28282 use None or actual-owner copy as appropriate. Preserve derived PartialEq and release Clone |
| crates/rdocx-oxml/src/text.rs |1048 RootAttributePlan,1156 capture,1227/1483/1519 record merge,6117 tracked builder. Existing Body test constructions53350/53394 use struct update and require semantic regression, not unnecessary literal edits. Natural DrawingML/text-box dispatch and same-census folds require exact additional source closure below |
| crates/rdocx-oxml/src/glossary.rs |2005 wrapper reader,2017 Empty literal None,2031 serialize_doc_part_body and2061 fixed wrapper stripping. Actual docPartBody wrapper authority stays distinct |
| crates/rdocx/src/document.rs |11943/11954 and40810/40821 exhaustive frame swap patterns,13027 matching pattern include current metadata.41624/45409 construction use explicit None or actual-owner propagation.17240/17296 general extractors unchanged in behavior.55955/55985 generated factories,56265 importer and all actual model/readback/cache/writer guards affected |
| crates/rdocx/src/field.rs |5428 rich merge-record Body construction propagates actual candidate Body metadata, not default None. No unrelated Field/provider redesign |
| crates/rdocx/src/comparison.rs |31101 synthetic test document Body construction uses None, preserve comparison ownership/equality semantics |
| crates/rdocx/src/template.rs |40 TemplateProgram, Native20783/20816/20946 initializer roles and55955/55985 factory attachment,1674 TemplateReplay and every existing variant construction/match,1698 replay blocks,2093 extraction callers,2202 replay splice,2454 canonical refresh.7335 existing literal and current tests migrate where needed |
| crates/rdocx-layout/src/table.rs |2429/2700 test literals use None, no layout product change |
| crates/rdocx/tests/integration_test.rs |21780/31283 literal migration and new current Native package/callback/Source controls in this existing carrier |
| crates/rdocx/tests/regression_test.rs |43666 literal migration and named empty-body regression cases in this existing carrier.19454/20403 are function return signatures, not literals |

No content_control.rs edit is earned by its function returning CT_Body. No new source file, module, trait, generic, flag, dependency or public Source API is selected. This list is the candidate approved-scope work list, not permission to skip the missing exact census/context design.

## Consumer map

| Rule | Entry points and outputs | Shared provider and caller policy | Lifecycle stages compared |
|---|---|---|---|
| Current nested empty result | Document::render_template(&Value)->Result<usize>, render_template_versioned(&Value,u32)->Result<usize>, render_template_with_formatter(&Value,&mut dyn FnMut(&TemplateFormatContext<'_>,&mut MailMergeFormattedText)->Result<()>)->Result<usize> at Native55472-55502 | Existing evaluation/import/replay, generated-only optional extraction. Versioned rejects wrong grammar before render. Legacy defaults unchanged | Open, evaluate, callback, import, replay, publish, to_bytes, reopen |
| Body/row/cell placement | Current physical programs and direct-zero policy, required-cell repair and row shell | Actual physical owner, not StoryId or text. Unknown/non-Body uses old path | Same scalar input on direct/nested current admitted routes |
| Body metadata | CT_Document natural Start/Empty, CT_Body new/default/Clone/PartialEq/read/write, Native staging/flush/setter/current proofs | Actual current record, effective input namespaces, original root R distinct from Body B | Parse, clone, replace, delete, full/frame/item/model writer, public save/reopen |
| Glossary/body-like wrapper | CT_DocPart.body assignment, glossary reader/writer, text-box Body readers | Wrapper metadata stays wrapper-owned, actual current content closure shared | Assign actual Body clone, serialize, reopen, compare child identities |
| Source/work and guard | Existing ScopedWordOperation compose/copy/repeat/finish and namespace classifier callers | Existing lifetimes, memberships, sticky failures, admission before allocation. Namespace permission separate from reuse | Zero, nonempty, retained gap, failure and retry |
| Downstream component | F338 actual checked text-box A3, whole F352 after F339, F362 Body operand | Actual integrated provider adoption required. No future caller declared fixed by this draft | Independent consumer LOCAL remains pending |
| Other bindings/layout | Python/WASM/CLI preserve opened/saved output, published lower Rust users construct CT_Body | Native render API remains native-only. Hidden public field is a real Rust source break. No new binding render surface | Final installed/three-host/SemVer/schema/render union |

## Behavior contracts and evidence

| Surface or placement | Exact behavior and boundary examples | Primary source identity and location | Local discriminator or pending evidence |
|---|---|---|---|
| Minimal first-empty/later-b1 | groups=[{items:[]},{items:[{name:b1}]}], reverse as independent case. Success count1, literal b1 once, no template markers, reopen agrees | F352 current-boundary-run HANDOVER and22-member manifest7fd6 prefix, existing sole F352 current-Base account | Re-earn current owned OLD semantic error then FIXED, no setup/constructor refusal credit |
| C direct selected sectPr | Actual public open succeeds, render retains `invalid template: whole-range importer changed direct item correspondence`, held input unchanged | Owner-boundary amendment76bcc8e3 and section-boundary runtime22-manifest8cf6d38b | Exact refusal control, not fixed success or unsupported-input claim |
| S1/S2 | S1 final direct sectPr outside selected range. S2 in-loop paragraph pPr Continuous section remains a Paragraph Item. Actual empty/empty/b1, count1, section positions0/1, final direct section3, geometry13001/17003, R/B retained on owner | Same original fixtures, genuine S1 scoped error and S2 successful-render metadata RED. Private later passes remain historical | Reopen and typed Continuous tails must actually execute. No fixture section removal or include_final_section_properties=true workaround |
| Generated zero/gap | Zero actual payload plus witnessed no retained contribution ->None. Eligible nonzero whitespace/comment/PI gap ->Some exact bytes/source. Physical element/sectPr/opaque/reference cannot be filtered into zero | Existing general selectors at Native17240/17296, selected Q517/Q520 | Byte/scoped agreement, raw gap exactness and strict negatives |
| Main Body record | Natural Start/Empty capture, declaration-only Some, None new/default/wrapper. Actual replacement/deletion/malformed interpretation | Lower14532,15117,15409/15458 and text1048/1156 | Full/frame/item/standalone, natural owner, equal separately owned clone, root/frame restoration |
| Namespace guard | Ordered all-declaration canonical conflict check, unchanged root/nested checks | Native3325-3355 current unsafe_serializer_namespace_prefix, sole F352 Q497 | Harmless first binding followed by conflicting second, custom/default/redundant/shadow, actual reopen |
| Parser and error scope | Preserve old errors and Q492 staging. Selected parser-yielded miscellaneous policy is bounded, not schema validation | Sole F352 Q492/Q493/Q520 | Malformed attributes/entities/duplicates, earlier resource/root versus later child/raw error and held input |
| Public storage compatibility | Exhaustive CT_Body literals/patterns break. Downstream add None or propagate actual owner | Verbatim selected Q460 disclosure above and source inventory | Workspace compile, three-host SemVer/F321 final. No release/version action in feature |
| Context/accounting availability | No current Body contextual builder or selected six-input merge. Exact overlapping capture integration not yet closed | Current lower text five-input merge and source pins below | Approval blocker under existing Q460/Q493/Q504, not an implemented provider |

## Dependency readiness

Formal dependencies are the registered completed F329/F331/F372. Their completion is a starting capability, not proof of this component. Normal claim/start still requires Root's actual current policy and approved plan. No dependency on unimplemented whole F339, F353 or F362 is added to this current provider. F405 cannot consume F362 terminal implementation to supply F362's own Body operand.

Whole F352 now formally retains F339 and F405. Every original A1-A9 remains required, including **all A6 LOCAL** on actual future F339 note/endnote/retained/intermediate/late-context allocation and binding. F338's original claim/history/Base stay unchanged. It remains blocked until an actual integrated complete F405 provider is adopted into its checked text-box caller and its A3 and remaining acceptance are qualified there. F362 retains actual F405 consumption plus its own terminal LOCAL. No private prototype pass, draft field, local prefix, source-ready proposal or favorable namespace classification completes a provider or removes any conjunction.

The complete F405 LOCAL below is the only proposed narrow provider gate. Actual scoped results, all component conjuncts, independent full design approval, clean implementation microscope and integration as consumer source ancestor are required before Root may use the workflow's dependency-prefix exception. Final rider debt stays explicit. No status change is authorized by this draft.

## Acceptance criteria

| ID | Input or setup | Expected observation or refusal | Consumers | Local test | Final gate or pending evidence |
|---|---|---|---|---|---|
| A1 | Original minimal first-empty/later-b1 and reverse | Actual admitted OLD error, FIXED count1/b1 once/no markers/save-reopen. No repair of constructors for semantic credit | Three Native render methods on current body | fx405_nested_empty_body_keeps_later_copy | Whole F352 retains original applicability, F338 own A3 pending |
| A2 | Zero outer, all inner empty, empty between nonempty,0/1/3, present empty scalar | Exact original order/count, no dummy content. Zero iterations no callback, present empty scalar one callback | Evaluation/replay/direct-zero body, row and cell | fx405_empty_cardinality_and_callbacks | Whole F352 new-context composition LOCAL retained |
| A3 | Plain outer, outer group.name A/B plus b1, C/S1/S2, retained opaque/reference/section/gap | Outer3 exact A/B/b1. C exact atomic refusal. S1/S2 positive section/owner observations and actual qualified R/B reopen | Current Body programs/real importer/general and template extractors | fx405_section_and_owner_boundaries | Whole F352 late companion payload LOCAL retained |
| A4 | Actual legacy/versioned/formatter, loop-only body/row/cell direct-zero vs nested, invalid cross-owner | Existing grammar, cell minimum paragraph/row policy and exact malformed errors. No unqualified text-box repair claim | Existing callers and physical grammar | fx405_placement_modes_keep_policy | F338 own caller plus future F339/F352 related discovery LOCAL |
| A5 | Distinct callbacks, payload/path/occurrence/location/order, active missing key and callback Err | Exact old delivery/count/order, no dry-run or skipped iteration calls. Immediate held model/package unchanged on failure | Formatter/native rendering | fx405_formatter_order_and_atomicity | F338/F339 callback context LOCAL retained |
| A6 | Current imports/copies/identities on zero/nonzero/retained gap | Actual already incurred effects retained exactly, no fake copy/GC or invented future allocation count | Existing current importer/preparer/publisher | fx405_current_import_effects | Entire original F352 A6 future F339 composition remains LOCAL, not final-only |
| A7 | Bad markers/end/types/key/body/source and old correspondence errors, retry | Exact first errors, original model/package/held observations unchanged, fresh/retry nonleakage | Native transaction and byte/scoped boundaries | fx405_first_errors_and_retry | Future F339/F352 context errors remain LOCAL |
| A8 | All actually reached generated/raw/foreign/sticky/Field-scoped and unscoped sources | Existing work and authority, all reads/copies/registration/repeat/finish/publication preserved, no quota/credit/refund/new enrollment | ScopedWordOperation, tracked emission, actual census and clone | fx405_source_work_and_sticky plus exact lower census controls | Q492/Q493/Q504 callable/source gap BLOCKS approval until closed. F353/F339 future union LOCAL retained |
| A9 | Independent/fresh/reopened renders, unrelated original F329/F331 values | No leaked emptiness/context, metadata survives, old unaffected vectors unchanged. Known Q865/F355 debt remains separately identified | Native and existing public readers/writers | fx405_fresh_reopen_and_controls | Installed/Python/Word/schema/three-host/hash/resource/full final debt remains pending |
| A10 | Natural Body Start/Empty/declaration-only/None, assigned clone and replacement/deletion/malformed records | Exact storage/currentness/Clone/Eq/read/write/frame/wrapper custody and selected compatibility disclosure, no bare-wrapper assumptions | Lower model, Native, glossary, rich merge | fx405_body_metadata_lifecycle | Q460 contextual builder exact-callable gap BLOCKS approval. F362 optimization separate |
| A11 | Q492 root-versus-child/error cases and Q493/Q504 genuine overlapping captures | Exact mandatory error priority and preallocation actual byte demand/pooled facts/default absence for all attempted/final physical captures | Real lower producer dispatch and current Source callers | fx405_capture_demand_and_priority | No successful unaccounted allocation, no substituted depth metric. Full source closure required before implementation |
| A12 | Harmless/default/custom declarations, canonical conflicts including second declaration | Correct shared guard result and actual successful/atomic failed publication, root and nested policy unchanged | Native setter/flush/local-edit/unsavable callers | fx405_current_body_namespace_guard | Independent microscope and final schema/Word union |

Rows A1-A9 are the current-component portion of every original F352 A1-A9. A10-A12 make the inherited shared foundation separately observable. No original acceptance or originally LOCAL requirement is deleted. The adopted causal crosswalk below retains exact later ownership.

| Original F352 obligation | F405 complete current-component LOCAL | Mandatory later composed LOCAL owner |
|---|---|---|
| A1 minimal groups first-empty/later-b1 and reverse | Real current OLD failure, then actual b1/count1, no markers and save/reopen | Whole F352 after F339 retains original minimal fixture applicability and outcome. F338's actual qualified textbox A3 is independently re-earned on its own caller |
| A2 zero outer/all-inner/empty-between,0/1/3, empty scalar | Exact actual count/order and formatter distinction, no dummy content | Whole F352 with future composition. Any new F339-context interaction is F339/F352 LOCAL, never final-only |
| A3 retained outer scalar/plain/opaque/section/reference and Q460 | Current outer3 control, C refusal, S1/S2/root/Body positive ownership and all shared metadata/namespace/source controls | Whole F352 repeats affected composition and keeps real late companion payloads. New F339 context behavior does not retroactively replace core owner proof |
| A4 versioned/legacy/formatter/loop-only, body/row/cell and admitted discovery | Actual current direct-zero versus nested placement and old malformed cross-owner controls. Do not assume text-box coordinate repair is shipping | F338 owns its introduced checked textbox caller's nested-empty/legacy/formatter completion. F339/F352 retain actual newly introduced related/companion composition LOCAL |
| A5 formatter payload/path/location/order/count and atomic failure | Exact current callbacks, no callback for zero iteration, one for present-empty scalar, no dry-run | F338 caller context and F339 late note/context callbacks remain their LOCAL, plus whole F352 A5 |
| A6 actual approved F339 notes/endnotes/late contexts/retained originals | Preserve actual current copy/import effects, do not invent future policy or count | Entire original F352 A6 stays mandatory LOCAL under whole F352 after actual F339. F339's own drain/context gate also remains LOCAL |
| A7 malformed markers/types/keys/body/source | Named current first errors and actual unchanged package/model/held state, no Err-as-empty | F339/F352 actual new-context errors and immediate-input atomicity remain LOCAL |
| A8 scoped/unscoped, generated/raw/foreign/sticky Field Source, accounting | All existing source/copy/work/sticky/registration/publication rules at real reached operations, zero as well as nonempty/retained-gap outcomes. No allowance increase, credit/refund/renewal | F353/F339 own future producer/context semantics and their LOCAL composition. Whole F352 keeps A8 on the introduced union |
| A9 fresh/retry/reopen and approved unrelated vectors | Actual repeated independent render/retry, no leaked flag/context and positive metadata reopen | Whole F352 preserves affected composition. Existing final Python/Word/schema/three-host/hash/resource riders stay where originally final, not a substitute for LOCAL |

## Test matrix

| Case | Modes or state combined | Expected difference or agreement | Wrong implementation rejected |
|---|---|---|---|
| T1 | Original minimal/reverse, body scoped, owned OLD/FIXED | OLD reaches semantic guard, FIXED count1 and b1/reopen | Initial-copy-only check, one-order patch, arbitrary Err credit |
| T2 | Byte and scoped exact generated zero versus unknown owner, wrong geometry, missing Body | Only genuine zero None, every unknown uses old result/error | Global empty guard removal, error catch, header equality association |
| T3 | Nonzero whitespace/comment/PI/numeric-S gap versus text/CData non-S/entity/Start/Empty/filtered sectPr | Exact lexical Some only eligible gap, no discarded retained content | trim, text-only inference, filtered-empty success, changed parser validation |
| T4 | Outer3, C, S1, S2 original physical section graph | Outer success, C old refusal, S1/S2 positive exact owners and sections | Section filtering, flag change, blank paragraph insertion |
| T5 | Body/row/cell zero/one/many, legacy/versioned/formatter, loop-only | Direct-zero and nested agree with each caller's current policy | Body shortcut leaking into required cell/table rows |
| T6 | No-metadata/default, Start/Empty local/inherited aliases/default/foreign/xml/unqualified/QName/escaped/declaration-only | Expanded identity, exact opaque custody and same current owner after full/frame/item/standalone/save | Generic capture dropping declarations, root-to-Body graft, equal-byte authority |
| T7 | Some redundant/current replacement/deletion, equal clone, malformed current record | Real semantic/frame/error effects with held old record unchanged | Ignore field in Eq/cache/swap, stale header arrays or manual cache clear |
| T8 | Parsed docPartBody versus assigned main Body clone, natural text-box Body | Actual wrapper authority plus current child closure, no main attrs transplanted | Fixed8 stripping, bare-prefix assumptions, generic body-like metadata propagation |
| T9 | Root bad/Body bad/late raw QName error/resource bound, Start/Empty | Actual first error and old checks retained, good root reaches late actual error | Eager new census replacing earlier errors, broad deferral/catch |
| T10 | Genuine outer raw SDT and nested typed DrawingML Body, direct paragraph drawing path, repeated siblings, attempted/final capture multiplicity | Exact independently derived byte/fact demand and preallocation refusal, default absence explicit | One active fold, name heuristic, late admission, renewed per-child allowance |
| T11 | Harmless first Body binding then canonical conflict, custom shadow/default/root used-unused cases | All actual declarations classified in order, root/nested/error rules unchanged | Prefix whitelist, first-entry-only or guard deletion |
| T12 | Sticky failure, callback failure, independent retry, held inputs/current Source-map mismatch | Exact unchanged receiver, real error not empty, retry clean | Swallowing Source failure, resetting operation, reinput/credit |

Use these risk-based combinations, not the cartesian product. Unchanged layout algorithms, Python/CLI rendering entry points and new template discovery/grammar expansions earn no local implementation here. Existing admitted physical placements still require their A4 controls. No final oracle may stand in for a missing LOCAL conjunct.

## Rejected alternatives

- Remove general first-item errors: admits unrelated empty/malformed/missing owner states and changes existing API policy.
- Skip import/replay because a nested data array is empty: loses already required errors, allocation/identity/callback behavior and retained owner content.
- Text-only emptiness, sectPr filtering or dummy paragraph: loses physical custody and differs from direct-zero policy.
- Old root/body byte graft or competing template serializer: stale owner/context and work authority.
- Reuse a private prepared source image: obsolete epoch, stopped qualification and no current provider proof.
- New public Source/context API, allowance, funding credit or helper flag: not selected and cannot solve missing accounting premises.
- Mark a partial F352 prefix complete or move its A6 to final: violates adopted ownership and genuine LOCAL requirements.
- Wait for F362's terminal to supply F362's own Body prerequisite: restores the semantic dependency loop.

## Test plan

The sole **test gate is regression**. The named fx405 tests above are proposed tests, not existing or executed selectors. Put public regression fixtures in the existing `crates/rdocx/tests/regression_test.rs`, public package/formatter/Source composition controls in existing `integration_test.rs`, lower record/census/parser controls in existing document.rs/text.rs/glossary.rs test modules and private byte/scoped/geometry controls in existing Native document.rs/template.rs modules. No new test file/module/helper is selected. Freeze complete test-only OLD source/diff/config/inputs before product edits. Build once per needed supported binary, authenticate actual Cargo manifest_path/test profile/features/build-finished executable, copy/hash before overwrite and earn each exact catalogue/body result. Preserve setup failures separately from actual semantic RED.

| Timing | Category | Test | Asserts |
|---|---|---|---|
| Current LOCAL baseline/fixed | regression | All A1-A12 and T1-T12, individual real results and first frontiers | Original minimal and S2 semantic RED, full fixed success, honest refusal controls, complete current component, no borrowed private pass |
| Current LOCAL sensitivity | regression | M1 remove only optional boundary, M2 suppress retained contribution, M3 erase Body field capture/clone, M4 omit actual local declarations, M5 restore blanket Native guard, M6 substitute single capture fold, M7 eager new interpretation | Each independently isolated site has a specific semantic kill: T1, T3/T4, T6/T7, T6/T8, T11, T10, T9 respectively. Exact restored affected bodies GREEN after each, no fixture edits or setup kills. Freeze concrete diffs/killsets and independently review before execution |
| Current LOCAL checks | scoped | Pinned scoped check/strict Clippy for rdocx-oxml, rdocx and rdocx-layout affected targets/features, fmt --all --check, prose exact affected tracked Markdown, sync_agent_skills.py --check, git diff --check | Actual successful commands/footers, no whole-suite or oracle per worker. Run only after separate source/compiler grant |
| Current LOCAL review | microscope | Independent full working review of actual complete component and final source pins | Zero D/S/N, exact source/callable/accounting and all results, provider handoff/integration |
| Consumer LOCAL, later | regression | Original F338 checked text-box A3 and remaining acceptance, whole F352 A1-A9 after F339, F362 terminal | Actual provider source ancestor and genuine caller composition, no private-prefix adoption |
| Final integrated | risk riders | /verify --full and /sprint-review, applicable installed/native/Word/schema/Python/three-host/F321/SemVer/resource union | Once over integrated union, actual version/schema/oracle pins and retained limitations |
| Final integrated | golden | python3 scripts/hash_harness.py --check | Exact existing49 baseline unchanged unless separately reviewed intentional delta, deterministic fonts, no rerecord |

Final packaging rider uses the workflow's applicable `cargo publish --dry-run` and `.crate` size checks once over the release/integrated union. Existing workspace full test excludes rdocx-py/rpptx-py. Any applicable binding WASM check remains in that union, with no new binding surface. Actual command configurations/selectors and complete work/grammar fixture literals must be finalized before design approval, not guessed at execution.

## HLD impact

- `docs/hld/03-architecture.md`: current-component owner, staged Source/Body context and actual downstream provider boundary.
- `docs/hld/04-opc-and-packaging.md`: Body record/read/write/wrapper/namespace/error/work and exact generated result preservation.
- `docs/hld/10-bindings-spec.md`: native empty/callback/refusal policy, hidden public field's real Rust source break and downstream literal migration.
- `docs/hld/12-testing-strategy.md`: complete current LOCAL and mandatory later composition/final riders, capture/sensitivity discriminators.
- `docs/hld/14-development-backlog.md`: F405 scope and true provider obligations consistent with F352/F362/F338.

Implement current intent in these exact files before final verification, without a changelog or claims of unearned future acceptance.

## Risk routing

| Trigger from risk-routing | Extra concern and check |
|---|---|
| Parser/serializer and XML relocation | Read HLD04 and06 serialization rules. Namespace-tolerant read, schema child order, exact opaque subtree custody, Body versus glossary/text-box parents, real save/reopen and final schema/Word |
| Public published Rust API and compatibility | Explicit source break above, workspace exhaustive-literal/pattern migration, final three-host SemVer/F321, publish dry-run and .crate size |
| Cached read facts | Actual replacement/deletion/clone/current field update reaches equality/cache/swap/readback. Held/fresh/reopened agreement, no stale scope authority |
| Grammar/scope/empty collection, shared semantic consumers | All current0/1/many, legacy/versioned/formatter and physical Body/row/cell rules, same-input different stages, first-error/atomicity controls |
| Bounded work/performance | Exact workload and actual capture/allocation/clone/classifier accounting, deterministic demand boundary and sticky Source controls, actual successful build bound to measurements. No new allowance or unmeasured proxy |
| External oracle | Differential-testing pinned primary/oracle versions, field-specific meaning and custody rather than Python byte equality. Deterministic font mode for renders |
| Capability ownership/evidence adoption | Genuine whole-component LOCAL, independent approval/microscope, integration/source ancestry and current metadata policy checks by Root, no unperformed oracle dependency gate |

No unit conversion, new trait/flag/crate/module/dependency graph edge, unrelated layout or release-script change is selected. Applicability of WASM/binding preservation is final union debt, not an invented new binding feature.

## Hash harness

Actual successful nested-empty outputs and Body metadata retention are intentional behavior changes with exact expected XML ownership differences. No zero-delta theorem is claimed. Future applicability inventory must inspect the actual49-case corpus for current template invocation, natural Body attributes/local declarations, opaque wrapper/clone routes and real producer census participation. Final49 harness is mandatory over the integrated source, baseline immutable, no worker rerecord. Explain and independently review any actual delta before integration. No harness, generator, PDF or corpus run occurred during design.

## Implementation checklist

- [ ] Close existing Q460/Q493/Q504 exact callable/context/census and source-work facts listed below, with finite ordinary source-addressed design proof.
- [ ] Finalize all concrete fixture literals, expected errors/counts/work vectors, actual proposed private interfaces/initializer census, supported test configurations and exact selectors.
- [ ] Obtain different independent full design review and Root approval before claim/start or source changes.
- [ ] Author/freeze current OLD tests and qualify actual semantic RED separately from setup/refusal controls.
- [ ] Implement generated optional result and checked splice transport, full Body storage/literal/pattern/Clone/Eq/read/write/context/wrapper/Native guard and preallocation accounting together.
- [ ] Pass every current A1-A12/T1-T12 LOCAL conjunct including callbacks, row/cell, raw/foreign/sticky Field/source work and all strict negatives.
- [ ] Independently preflight and execute meaningful isolated sensitivities/restoration, then scoped checks and full independent implementation microscope to zero findings.
- [ ] Update all listed HLD intent, prepare exact evidence/source handoff and integrate provider before downstream adoption.
- [ ] Keep all later F352/F339 A6 and other composition LOCAL, F338 caller, F362 terminal and final union debt pending until actually earned.

## Open questions

| ID | Affected F-IDs and A-IDs | Decision and recommendation | Status and answer/source |
|---|---|---|---|
| Q-S961-INT-1308 | F405 whole component, F352/F362/F338 | Adopt complete current provider, never partial whole-F352 completion or dependency waiver | Answered at registration/adopted causal crosswalk. No implementation/provider completion |
| Q-S961-INT-460 | F405 A3/A10, F362 operand | Keep selected hidden public field and source-break cost. Close exact current private Body opening/context and common merge callable/lifetimes without depending on F362 terminal | Selected storage policy answered. Concrete proposed private opening/context/six-input merger selected in current-source closure. Not implemented. Glossary content-loop input/destination handoff remains joined to Q493 before approval |
| Q-S961-INT-492 | F405 A7/A11 | Mandatory root capture and staged exact interpretation, old error priority and six historical rows retained | Selected policy answered. Current producer/census primitive/error mapping and literal priority fixtures still require source-addressed closure |
| Q-S961-INT-493 | F405 A8/A10/A11 | Genuine effective namespace handoff and preallocation exact closure demand, body-like wrapper authority distinct | Selected policy answered. Exact current callee/dispatch/demand/facts transport and failed glossary row's complete fixed/reopen proof remain LOCAL, not historical completion |
| Q-S961-INT-497 | F405 A10/A12 | Ordered canonical conflict classifier, no blanket Body guard/whitelist, root/nested/optimization guards unchanged | Selected policy answered, actual implementation/cost/Native tests not earned |
| Q-S961-INT-504 | F405 A8/A11 and downstream users | Genuine simultaneous numeric capture folds, existing census traversal/physical dispatch, no proxy/late allocation check/Source invention | BLOCKING exact current integration/operation-accounting closure. Do not reopen stopped private Source-origin preparations. Finite ordinary next proof is a read-only current-callee table mapping each actual natural main Body, typed DrawingML text-box and overlapping raw capture to existing admission-before-allocation, namespace/default-fact and copy/clone/publication calls with their actual signatures/errors. Any genuinely unavailable operation returns to normal design disposition, not a fictional callable |
| Q-S961-INT-517 and Q-S961-INT-520 | F405 A1-A8 | Exact generated association/geometry and parser-yielded gap policy, conservative unknown fallback | Selected policy answered. Candidate signatures above prospective. Concrete proposed named variants/facts and initializer/replay/splice mutation inventory selected below, including fourth retained-contribution helper operand. Full literal source/grammar/error fixtures and no-element census mapping still need closure before approval |

No new question ID is allocated. Existing selected policy is not reopened for user confirmation. INT recommendation is to complete these finite ordinary current-source facts and independently review the full draft, preserving every accepted obligation. If closure reveals a truly missing public API, storage carrier or unselected helper/module, stop the design at the precise missing operand for Root disposition instead of bypassing it.

## Source and evidence pins, contract closure and readiness limits

Author read canonical AGENTS/CLAUDE/WORKFLOW and generated design/risk-routing adapters, with canonical design, risk-routing, differential-testing and HLD-discipline references. Author previously wrote bounded owner/readiness facts and independently reviewed the different causal ownership proposal. This new plan is authored work and needs a different full reviewer. No self-recertification is claimed.

Current source facts are read-only. No Cargo, target, controller, private prototype, Source-origin investigation, Word action, source mutation, shared tracker/status or commit was performed for this draft. Existing unrelated shared-record edits belong to Root. Historical failure/pass epochs retain their identities, all failed/unrun tails and limitations. Prior private S1/S2 passes do not implement Q460/Q493/Q504 or qualify any current provider.

| Pinned input | SHA-256 |
|---|---|
| `.claude/plans/F-X352-design.md` | `b64cf12b9714602fbbdd44e2288420b4872a3443b3573446d07d0d5edd24eb52` |
| `.claude/plans/F-X362-design.md` | `d3d18ac5f2ec62a040f368bbe6564fc2bd647c7a279cb8fa7e471ff79b017fbe` |
| `.claude/plans/F-X338-design.md` | `1dbc249e94091f4e4889b618f2c325b3a25cca163d92a0bea2103a4e58dd8812` |
| `.claude/scratch/F-X352-current-source-boundary-20261121/CAUSAL-RESTRUCTURING-PROPOSAL-20261129.md` | `647d763ca0ec8c7a71551977243cd87a2646470ed5d2d7c2f4887ca0c3a27439` |
| `.claude/scratch/F-X352-current-source-boundary-20261121/OWNER-BOUNDARY-PROPOSED-AMENDMENT-20261129.md` | `76bcc8e3c5a464a67fc80ee697178009fc53a0de007090e807d514cd0d91e50b` |
| `crates/rdocx/src/template.rs` | `04d99262701706c250c4106c9fe7aab27f86d90fb5aa2c7ac9b272245b52d36a` |
| `crates/rdocx/src/document.rs` | `4b9b30ee7cbdcf93f44ba8106b52a1b0fedfcdaaf3b99d03e0931822e7120322` |
| `crates/rdocx/src/field.rs` | `18dbb9201e2f4c4edaa155dee64a9a32cc3db5d4a94a697e8a493011548f5491` |
| `crates/rdocx/src/comparison.rs` | `31c31b7401800e40278c8be80a4a65840cde048f600703f47a2676f0df46ecc4` |
| `crates/rdocx-oxml/src/document.rs` | `05b310c80bf75078136dcf463375ef958cba03d878821a8ab7e44a5470e4440c` |
| `crates/rdocx-oxml/src/text.rs` | `558c79bbf65cfecd54078bdc00c4ded850126a9eece325d6ce47264c28c3fb51` |
| `crates/rdocx-oxml/src/glossary.rs` | `75e1627df37b7e8a5d7adc490b67be154d4ebec9b57c5c1363713761683dee88` |
| `crates/rdocx-layout/src/table.rs` | `5895a7acbc929ac4f2b84318a224928604875e0f791d260bfcf3b447f4f035a4` |
| `crates/rdocx/tests/integration_test.rs` | `329c7af117dd34e998a830c20eae1b8f6de19f3acb134807cd960fcb70f3a826` |
| `crates/rdocx/tests/regression_test.rs` | `58e3b0e7588c275da7e1bd623fdd6a9a8ae48ab50bfa455ab53393380d073bd0` |

Causal proposal647d763c and independent reviewff1df5c4 supply bounded ownership adoption only. Owner-boundary76bcc8e3 and independent review1aceeefa preserve C/S1/S2 classification. The complete old records remain in the existing F352 support packet and sole plan. Final runtime evidence must authenticate exact current frozen inputs/configuration/build artifacts and actual results, not derive expectations from future output.

**Draft is not approval-ready.** Current-source closure below specifies proposed contextual opening/merger and replay-fact/mutation interfaces. The actual glossary input/destination handoff, exact simultaneous attempted/final capture census/accounting integration, complete literal priority/work fixture inventory and final executable LOCAL selector closure remain factual gaps under their existing IDs. These are current LOCAL/design prerequisites, not moved final debt. Actual full/provider/source readiness, formal dependency completion and final native/installed/Word/schema/three-host/hash/resource/full gates remain unearned.


## Current-source closure revision, 2026-11-29

This normal draft continuation replaces no current product implementation. The incoming sole draft is6d1eaa8b0fb0ab0d00c2bcbe859c90c6575ce37c366f4e76b9d2a69e2fd2abc1. Current canonical checkpoint at the start of this pass is cf0efa7f0f370ff2d596a4d3fab890ecc79a2b62. The existing source pins above remain exact for the inspected product. No private candidate, stopped investigation or held tree is consumed. All A1-A12, T1-T12 and the original F352 A1-A9 LOCAL/composed obligations remain mandatory.

### Q460 concrete proposed owner and context route

Current lower text.rs:1519 merge_root_attributes and:1483 push_root_attribute_record_in have five operands. ParagraphStartContext and CT_Body::root_start do not exist. The following are selected proposed changes, not claims that the current source already offers them. Reuse the F362-selected concrete grouping while making F405's Body producer independent of F362's terminal implementation:

```rust
struct ParagraphStartContext<'ctx> {
    destination: &'ctx EmittedBindingSnapshot,
    omission_guarantees: u8,
    late_w14: bool,
}

fn push_root_attribute_record_in(
    target: &mut BytesStart<'_>, raw: &[u8],
    replaced: Option<(&str, &str)>, role: XmlWriteRole,
    emission: Option<&FieldXmlEmission>, context: &ParagraphStartContext<'_>,
) -> Result<()>;

fn merge_root_attributes(
    target: &mut BytesStart<'_>, input: &RootMergeInput<'_>,
    replaced: Option<(&str, &str)>, role: XmlWriteRole,
    emission: Option<&FieldXmlEmission>, context: &ParagraphStartContext<'_>,
) -> Result<()>;

impl CT_Body {
    pub(crate) fn root_start<'em>(
        &self, role: XmlWriteRole,
        parent: Option<&EmittedBindingSnapshot>,
        emission: Option<&'em FieldXmlEmission>,
    ) -> Result<FieldXmlStart<'em, 'static>>;

    pub(crate) fn write_marked<W: std::io::Write>(
        &self, writer: &mut Writer<W>, mode: PartWrite,
        mark: &mut dyn FnMut(&Writer<W>),
        work: Option<&mut WordOperationWork>,
        parent: Option<&EmittedBindingSnapshot>,
    ) -> Result<()>;

    pub(crate) fn write_contents_marked<W: std::io::Write>(
        &self, writer: &mut Writer<W>, mode: PartWrite,
        mark: &mut dyn FnMut(&Writer<W>),
        work: Option<&mut WordOperationWork>,
    ) -> Result<()>;
}
```

ParagraphStartContext and root_start's substantive implementation live in existing text.rs, so its fields and snapshot internals stay private. No public context carrier or builder is introduced. root_start creates the actual w:body event, parses/merges the current record, applies the existing Source versus Publication QName policy and prepares the emitted opening. It directly constructs the context from the borrowed actual parent. None uses a local empty EmittedBindingSnapshot with omission0 and late_w14=false, never ambient parent guesses. Some uses the actual caller-owned snapshot, its real nearest-frame omission policy and effective canonical r/mc/wp bindings, with the existing foreign-binding restrictions. Read existing snapshot Rc frames, not document history or a Source identity. late_w14 is the actual inherited fallback flag, not unconditional true. Resolve explicit w14 binding versus fallback only at the existing lazy merger leaf. The merger consumes context.destination at that leaf and context.omission_guarantees where it currently reads ROOT_BINDINGS. Source's early attribute-preserving branch remains before Publication rewriting.

No reference escapes root_start. Its FieldXmlStart owns the static QName/opening storage and borrows only emission for 'em. The parent snapshot owns the existing Rc chain and outlives the synchronous call. The record is neither stored in CT_Body nor returned as a Source/permission. Existing FieldXmlStart::root_record and RootAttributePlan::merge_run_root keep their substantive parse/resolver/canonical-piece bodies, construct context directly at their real current writer adapter and pass it to the same six-input merger. They do not introduce a second ambient merger. Existing paragraph writing still owns its actual Source reset, opening and paragraph_frame. F362's future prepare_xml_start_at and text-terminal work are not introduced here.

CT_Body::write_marked remains the substantive wrapper owner, adding the explicit sixth operand parent above. Current to_xml at15114 passes None, the actual CT_Document call at15631 passes Some of its actual writer snapshot, and the glossary call at2042 is replaced by the content-loop call. These are all three current call sites. After its old model admission, it snapshots the actual emitted parent when invoked under the document root, prepares the Body start, installs the actual emitted Body scope for children and final sectPr, then restores it with the existing guard on every exit. Standalone CT_Body::to_xml establishes no unrelated parent before this operation and passes None. CT_Document full/frame writers and per-item/model Source writers prepare Some from their actual current document-root/ancestor scope, adding the current Body opening scope at the same physical layer before child serialization. The frame omission policy remains separate from resolved omission guarantees. Frame omission of children does not omit the current Body opening or final section.

write_contents_marked is the extracted substantive child/final-section loop, with two actual consumers: Body's own wrapper writer and glossary's actual docPartBody publication. Its generic Writer is used by the existing Vec writer and tracked template output writer. It performs existing model admission, whole/frame marking, current child writing and final section order. It does not write, strip or clone a Body envelope. Glossary serialize_doc_part_body at:2031 preserves expanded_root_wrapper(source)'s actual wrapper and source mapping, enters that wrapper's actual scope and invokes this content core. It never transfers main Body root_attributes to docPartBody. Remove the fixed <w:body>/offset8 detour at:2061-2072. Parsed text-box/docPartBody/root-unavailable readers still use None.

The exact construction/pattern table above remains the exhaustive current inventory. The glossary assigned-main-Body child-scope handoff is still a Q493 prerequisite: wrapper destination scope and the assigned Body's actual input declaration context must both reach child closure without emitting main Body metadata on docPartBody. The proposed content-loop shape alone does not prove that handoff. Its eventual context operand and the actual write_body_content adapter must be closed together with the capture accounting, rather than using the wrapper scope as the input scope. In particular Native11943/11954 and40810/40821 swap and restore content, sect_pr AND root_attributes. Native13027's exhaustive match compares the actual field with shell.body.root_attributes, retaining all later-child checks even after mismatch. Native field.rs:5428 clones the actual candidate Body record into each real rich section. Synthetic comparison/layout/test bodies use None. Existing struct-update literals retain their actual base field. Debug Clone charges the actual optional record length before and after its successful clone through the existing note_model_clone interface, rather than zero. These source changes are part of the same current component, never a compile-only `..` migration.

### Q517 concrete proposed replay facts and mutation census

A geometry-only optional extractor cannot establish the promised retained-contribution condition. Select the fourth private bool operand in the two proposed template-only helpers above. It is an actual caller witness, not an option that bypasses ordinary extraction. Unknown proof never calls the optional route. Both current general extractors retain their existing three/four current operands and nonempty error behavior unchanged.

In existing template.rs, use the concrete private fields below. They are new proposals, not current types:

```rust
#[derive(Clone)]
pub(crate) struct GeneratedBodyReplay {
    pub(crate) body: std::ops::Range<usize>,
    pub(crate) payload: std::ops::Range<usize>,
}

#[derive(Clone)]
struct ReplayFacts {
    generated: Option<GeneratedBodyReplay>,
    retained: Option<bool>,
}

enum TemplateReplay {
    Scoped {
        source: rdocx_oxml::document::ScopedWordSource,
        facts: ReplayFacts,
    },
    Unscoped { bytes: Vec<u8>, facts: ReplayFacts },
}
```

TemplateProgram gains crate-private optional generated: Option<GeneratedBodyReplay>, because the real constructors are in Native document.rs. The three current physical inventory/grammar constructors in Native20783/20816/20946 initialize None. Only existing successful template_fragment_program and template_fragment_program_from_source factories at55955/55985 attach Some for their actual Body wrapper, after unchanged namespace closure, composition, inventory and unique-program checks. Compute physical body/payload coordinates from the literal generated wrapper lengths and actual closed-payload length, checked before moving storage. TemplateProgram.raw and its retained Source are Body-owner-relative after inventory, so subtract that actual owner range start from whole-wrapper coordinates. In the current factory this is body0..(8+closed.len+9), payload8..(8+closed.len), with the exact generated <w:body> and </w:body> lengths. Check correspondence to that actual factory result, not a later equal header. The surrounding document wrapper is not part of program.raw. StoryId::Body alone never authorizes this. Fresh package inventory, rows and block-control owners stay None. Clone copies actual associated geometry but cannot create membership or renew any Source fact.

retained None means unknown. Some(false) means this actual replay appended no selected Item or retained payload byte. Some(true) means at least one actual Item, nonzero gap or successful Some copy contributes. The owner wrapper itself is excluded from this payload statement. It is independent of text content, so an empty-text paragraph, reference, opaque Item or section-bearing Item is positive. Output lengths come from actual returned bytes before moving them, not a second render or materialization. No retained fact substitutes for direct physical owner/payload census at extraction.

| Current mutation/pattern sites | Proposed fact handling |
|---|---|
| bytes/into_bytes at1680/1687, including test construction/patterns at6371,6703,6836-6898 | Match named variant payloads. Borrowed bytes unchanged. into_bytes finishes the same real scoped source exactly once. Snapshot needed facts before consuming it, keep its current Vec return, and discard facts when a caller intentionally crosses into an unknown byte-only boundary. Test callers that lack a real generated factory supply generated None, retained None, never fake proof |
| replay_program_blocks initial output and Item source construction1745/1751 | Empty actual expansion starts retained Some(false), generated None. Item-selection source/raw copies preserve old effects. Do not declare retained until its actual successful append. Every actual Item append makes retained Some(true), even if its text is empty |
| Child composition/splice1836-1858 and scalar formatting1863-1921 | Keep actual Source versus bytes storage. Transform known geometry only for checked exact containment in the one changed payload. Otherwise clear generated and use retained None. Scalar publication is positive Item content. No equality-based preservation after parse/write |
| Gap append1935-1948 | Nonzero actual gap is retained Some(true), regardless of text projection. Zero gap does not alter accumulated known facts. Existing gap stale/error and source-copy work execute before facts update |
| Repeat import, correspondence and replay2018-2060 | No shortcut based on future emptiness. Existing copy/import/first-name/effects occur before recursion. Only the returned replay facts describe that actual result. Immediate copy.is_empty and row paths keep their current policy |
| Row trim2070-2089 | Existing checked trim and actual storage stay unchanged. Clear generated, retain only known facts justified by its real selected row output. It does not use the Body None route |
| Body wrapper/optional extraction2093-2123 | Add actual wrapper-prefix length to known body/payload coordinates with checked arithmetic. Supply retained bool only when Some and actual physical Body eligibility is preserved. General extractor remains fallback for every unknown. Append None as nothing, Some bytes/source as positive, using existing real compose/closure/copy operations |
| replay_program_blocks final fold2128-2140 | Compose/move the same pieces once, snapshot actual length before moves, fold retained OR only if all constituent facts are known. Do not create a generated Body association for a fragment fold |
| restore_paired_copy_root2150-2180 | Existing original opening restoration and Source/byte behavior remain. If the entire changed opening precedes a known payload with proved owner geometry, rebase by exact new-opening-minus-old-opening length. Otherwise clear generated/retained proof and preserve general behavior. Never infer from equal headers |
| replay_program early repeat2227/2229 | Retain old repeat/copy. Copy generated only from the real current program. A known nonzero payload is positive, zero payload is not enough without the witnessed copy state. Required-cell repair remains conservative |
| canonical_root_base2454 and final replay splice2260-2283 | A newly inventoried root begins None. Preserve association only when its exact generated owner is still the actual base, not matching bytes. For known payload P and replaced W contained in P, P.start is unchanged and P.end becomes checked P.end-W.len+output.len. Add actual retained prefix/suffix intersections with P, not envelope bytes, to the output retained fact. Body.end shifts by the same exact delta. Any crossing/unknown owner loses proof and uses the old path. Required-cell repair clears generated eligibility |
| publish matches3061/3159/3224 | Move the same final Source or bytes into existing publisher once. No new output, enrollment, credit, repeat or finish is introduced merely to consume facts |

The optional helpers repeat existing owner/direct-Item scans and ordinary nonempty behavior on that same actual candidate. They return None only when retained_contribution=false, exact known generated payload is zero and the actual complete scan proves no hidden direct element or retained contribution. Nonzero eligible lexical gaps return Some with exact actual bytes or same-operation source. Start/Empty including filtered sectPr, non-S content, malformed or uncovered owner/payload cannot become None. Q520 parser-yielded comment/PI policy and old Text/CData/GeneralRef first errors remain unchanged. No empty ScopedWordSource, error catch or Source reconstruction is authorized.

### Q493/Q504 actual joins and the remaining precise design gap

The current primitives are source-addressed, but they do not yet prove a complete simultaneous attempted/final-capture fold. The following is the finite current call table, not a claim that a new planner exists:

| Actual callable | Physical dispatch and allocation/accounting join |
|---|---|
| lower document.rs:8953 plan_original_capture_records(WordXmlInput, prefixes, root_owner, consumed_owner, &mut CaptureDeclarations) -> WordSourceResult<(ConstructorFailures, OriginalCaptureWork)> | Calls inherited_capture_declarations then existing seven-input plan_capture_with_context at8972. Its first step qualify_constructor_failures at4109 records real constructor outcomes. The subsequent existing event walk pools declarations and numeric work. No new whole-input traversal is selected |
| plan_capture_with_context at9074-9158 | classify_original_capture currently grants run/hyperlink owners, with nearest owner.last_mut. A typed drawing capture uses open_raw and captured declaration sets. This is not a simultaneous new typed Body closure planner and cannot be relabeled as one |
| admit_original_capture_records at9300 | OriginalCaptureWork::admit at8921 executes BEFORE recursive typed construction. Current current_bytes uses actual attribute byte facts plus pooled namespace facts, and retained_owner_work supplies the existing allowance. New exact demand must join here before any expanded record allocation, not after a constructor has allocated it |
| actual drawing.rs:1930-1970 text-box read | capture_ns_element first copies the actual subtree. Real cursor.field_input may associate its actual span. It then executes input.close_namespaces or text::raw_with_external_bindings, constructs an actual Reader over the result and calls CT_Body::from_xml_with_prefixes_and_owner_bindings_until. Main Body metadata remains None for this txbxContent wrapper. This capture can exist without an enclosing SDT and can overlap an enclosing raw capture |
| text.rs:31868 raw_with_root_bindings_and_map_in(raw, bindings, source_values, emission, source_map) | Already computes exact emitted lexical framing, declaration key/value bytes and checked total before reserve_inner_xml and Vec::with_capacity. Mandatory primitive/error semantics live here. The new simultaneous sizing fold must reproduce this actual per-output demand without an extra input scan, not use owner depth as bytes |
| Native scoped composition and copies | Existing compose_sources, close_source_namespaces, repeat_source and finish_source remain actual operation calls, with membership, sticky failure and paid copy/allocation unchanged. Optional extraction does not refund prior work or skip any reached closure |

An independent literal demand can already be fixed for the NEW main Body record:22 framing bytes plus each decoded nonnamespace attribute's name.len+4+escaped-value length, plus each physically retained local/required declaration exactly once in that record. A declaration costs9+escaped-URI length for default, or10+prefix length+escaped-URI length for named. For k:b="&amp;" with local xmlns:k="urn:k", demand is22+12+16=50. Declaration-only xmlns:k="urn:k" is38, declaration-only xmlns="urn:d" is36. None with no captured declarations/attributes is0. Physical repeated records each incur their whole demand. Namespace pool deduplicates facts only, never physical demand. Explicit default absence is a real pooled (empty,empty) fact where the existing closure needs it. Arithmetic/pool/iterator/namespace errors stay real.

**Remaining blocker is narrower than an unspecified accounting API**: current ConstructorFailures and its consumer do not expose an ordered inventory of every actually attempted typed txbxContent capture/closure/reparse under a late-failing drawing constructor, independently of its final raw fallback. That inventory must be proved against the actual drawing reader's stop/skip/first-only branches before choosing its concrete field shape or a shared dispatch factor. Nearest-owner open_raw and weighted admission copy_depth do not establish attempted multiplicity. Adding an unproved Vec of spans or trusting Word-looking names would fabricate the missing physical correspondence. Existing source shows the independent actual capture call above, but this pass has not proven every late-error/first-only branch needed to name a safe shared predicate. Do not implement Q493/Q504 or approve F405 from this partial table.

The next bounded normal source-design step is to enumerate actual drawing capture calls and constructor stop/skip branches against qualify_constructor_failures's corresponding DrawingContainer/DrawingWalk/DrawingConsumed states, then select one existing-file private dispatch/attempt record used by the real constructor qualifier and numeric fold. Specify each root span, input effective scope, actual attempted multiplicity and final retained multiplicity. If it requires changing drawing.rs, explicitly add that existing file and substantive shared producer policy to this same draft, replacing the earlier no-drawing-product-edit limitation only after the exact source proof. No new module, public API, generic, quota, Source role or runtime probe is implied. Current LOCAL cannot be replaced by final resource tests.

### Literal fixture and command closure status

The exact original core fixtures are retained at .claude/scratch/F-X352-current-boundary-source-prep-20261121/TEST-ADDITION.rs, and C/S1/S2 at .claude/scratch/F-X352-section-boundary-source-prep-20261121/TEST-ADDITION.rs. Their literal source and hashes are frozen in this pass's scratch bindings. Use the source literals, not their old diagnostic helpers or observational-return oracles. Current core is the five paragraph lines outer-for, inner-for, item scalar, inner-end, outer-end. Data groups=[{name:A,items:[]},{name:B,items:[b1]}] and reversed groups require count1/text b1. Insert group.name before inner-for for outer3 A/B/b1. C's direct selected sectPr retains the exact correspondence error. S1's final direct section remains outside the repeat. S2's paragraph Continuous and final13001/17003 geometry remain exact, with both qualified R/B retained. No optional flag enables filtered section removal.

T6 main-record numeric literals50/38/36 above are new independent record-size expectations, not measured future output. T7 directly replaces/deletes/malforms actual current storage and verifies equality/frame/cache/swap/rollback. T11 uses first custom binding then conflicting canonical binding, not first-only classification. T2/T3/T9 require explicit source literals for unknown geometry, gap event variants and all six inherited root-priority rows before approval. T10 additionally needs the unresolved physical attempt inventory above. Its full fixed literal/work vector cannot honestly be declared closed now. Existing malformed controls retain their exact old first cause, not arbitrary Err.

Supported future compiler configurations are fixed: pinned Rust1.97.1-aarch64-apple-darwin PATH, RUST_MIN_STACK=8388608, locked/offline/jobs2 and one exclusive claimed-tree target. Existing regression_test and integration_test each use cargo test -p rdocx --no-default-features --test <carrier> --no-run --locked --offline --jobs 2 --message-format=json. Existing lower libtest uses cargo test -p rdocx-oxml --all-features --lib --no-run with the same locked/offline/jobs2/JSON suffix. Native private libtest uses -p rdocx --all-features --lib --no-run with that same suffix. These are supported existing artifact shapes, not launches. Select successful actual manifest_path/target/profile.test executable and positive exact catalogue before each body, preserve copied artifact hashes and stop at actual first unexpected frontier. No pkgid suffix assumption or stale fallback.

The A1-A12 fx405 names remain the exact proposed body names, with actual module prefix determined from the existing enclosing module at authoring and positively discovered in the built catalogue. Root-level carrier names receive no invented ::tests prefix. Full command/selector closure still needs the literal T2/T3/T9/T10 cohort to choose exact lower/private body locations and names. Do not call an uncompiled name an existing callable or spend a compile solely to discover basic source placement. All current LOCAL conjuncts remain before approval/provider completion, including the original future composed obligations retained in the ownership crosswalk.

### Disposition

Q460 now has concrete proposed context/merger/opening signatures and lifetimes, with every current construction/pattern disposition retained. The content-loop entry has a proposed shape, but its glossary input/destination handoff still requires Q493 closure. Q517 has a concrete proposed named-variant fact carrier, explicit missing retained-contribution operand and finite construction/mutation/consumer table. These selections need independent semantic review and eventual compiler proof, not self-approval. Q493/Q504 attempted-capture correspondence and the dependent literal/error-priority/command closure remain precise unmet draft prerequisites. The sole plan stays draft. No implementation, Source credit, provider completion, gate waiver or user confirmation is claimed.


INT draft disposition, 2026-11-29: bounded recursive-publication contract pass1 reports D1/Q1325, an absent observable selector between parsed/mutated and separately assigned Body None values, and D2/Q1326, missing concrete active-account/map/receipt operands at the raw publication boundary. Root adopts both recommendations for normal design remediation. Supporting complete image76717f13 is not approved or applied. The sole plan remains draft with all original acceptance and dependency obligations.


INT draft disposition, 2026-11-29: full independent combined contract pass1 finds Q1330 MODEL held-input capacity and Q1331 separate Body refusal/old Result priority contradictions. Root selects retention of both explicitly normative Q504 policies, with concrete acquisition, account/channel and caller reconciliation before approval. No replacement output-derived capacity or old-checker input changes are authorized. Q1325 uniform None and Q1326 actual map/receipt closure remain supported. Full image9196e630 is not approved or applied. All original contracts, LOCAL and final riders remain.


INT draft disposition, 2026-11-29: full independent contract pass2 closes prior Q1330/Q1331 proposed policy conflicts and identifies Q1339, the actual ordered cached projection/unit-refresh creator and inherited-parent seam. Retain selected held MODEL capacity and separate Body channel. Extend the concrete caller/acquisition/fallback/mutation-finalizer closure before approval, including actual Native crossing and direct ordered override views. Proposed image4bf6d8cc remains unapproved and unapplied. All prior None/map remedies, A1-A12/LOCAL and final riders remain.


### Q-S961-INT-1339 continued, actual Native preflight and layout callers

Independent full contract pass3 D3 closes the direct ordered helper and unit-refresh seam at proposed-policy level, but actual validate_model_resource_limits calls preflight_current_field before staging/template preparation, while the proposed layout_for_options preflight caller does not exist. Shipping rdocx-layout engine SourceRegistry, stored-note cache and ordinary projected-run preparation also reach selected validation, normalization and projection without inherited parent transport. Root adopts the exact actual validator and cross-crate LayoutInput/engine routes, with concrete root timing, held lifetime, context/API/file migration, standalone compatibility, cache acceptance, optional catches and old escaping Results. Do not charge those real closures to independently renewed Field accounts or finalize an outer account that never received their work. This continues Q1339, with no extra question ID or claim of runtime failure. F-X405 remains draft.


## Q-S961-INT-1348, F-X405 rendering account lifetime

Independent full contract pass3 D4 finds that prepare_field_display finalizes and drops its owner before actual HTML emit_prepared_field and Markdown collect_field_segments call public projection again, including recursively prepared child Fields. Root adopts one concrete genuine parent lifetime through both renderers actual output acceptance, no derived-candidate acquisition renewal, and complete recursive/optional/fallback/partial-output and old Result behavior. Include markdown.rs and actual shipping projection callers, material public bridge/context compatibility, and independent caller/acceptance discriminators. Preserve the selected MODEL capacity and separate Body channel. F-X405 remains draft.


## Q-S961-INT-1349, F-X405 held glossary acquisition

Independent full contract pass3 D5 finds that for_document and field_body_work cannot acquire current typed glossary storage even though prepare_current_field_models normalizes Fields in every current glossary docPart under that same parent. Root adopts actual current held glossary and every selected staged-owner acquisition before mutation, shared-storage deduplication and concrete cross-crate factory operands. Names, generated serialized copies and historical package alternatives do not earn held storage. Add independently summed with/without glossary capacity and same-parent staging controls. Preserve the original actual held entry forest policy. F-X405 remains draft.


## Q-S961-INT-1354, F-X405 actual detached Table layout entry

Independent full contract pass4 closes prior Native/layout, renderer-lifetime and glossary findings at proposed-policy level but finds the public table::layout_table entry accepts a real borrowed CT_Tbl independently of LayoutInput. The proposed for_layout factory has no detached Table operand or concrete TableBlock finalizer. Root adopts actual borrowed-table acquisition with current input forest, owner/slot deduplication, concrete standalone creator and otherwise-successful TableBlock acceptance, plus unchanged inherited traversal and old Result policy. Do not clone a BodyContent wrapper, acquire per-cell roots, borrow unrelated document storage or leave the shipping path outside the selected parent policy. Add independently summed detached/in-forest repeated-owner acquisition, admitted ordered Field/raw/context and healthy layout controls. Disclose the exact factory/context/API/caller/work/compatibility change before approval. F-X405 remains draft until the new finding is independently closed, with all prior controls and final debt retained.


## NONAUTHORITATIVE complete proposal7 reconciliation

The following support is a proposed successor only. It preserves the sole canonical draft above verbatim. Accounting7 and proposal7 supersede prior6's incomplete public factory and accepting-parent assertions, including the false layout preflight edge. Recursive publication5 retains Q1325 uniform current None and Q1326 actual map/foreign/consumed receipt. Actual proposed concrete callables are unavailable until approved implementation. No old LOCAL/future/final gate is waived. Different full pass4 and Root adoption are required.

# Preserved source census and reconciled private projection signatures

NONAUTHORITATIVE support. Current facts below are retained from proposal4. Only its three conflicting owner/refusal paragraphs are replaced with proposal5 decisions. No source/runtime result or approval.

## Source facts closing the suspected unbounded selection chain

Citations are current lower text.rs unless another file is named.

| Actual function | Exact observation and selected disposition |
|---|---|
| accepted_run_paths19320 -> accepted_paragraph_run_paths18435/append18442 | Enumerates already modeled runs, controls and revisions. BoundaryOwner::Wrapper explicitly continues at18464. No raw-wrapper paragraph parse |
| accepted_run19326/accepted_run_segments19330 | Resolves indices into stored runs/controls/revisions. No parser or mutable materialization |
| CT_Sdt accepted paths/segments, content_control1906-1969 | Traverses stored inline Run/nested control/accepted revision. Paragraph/Table/Row/Cell/RawXml variants are explicitly not accepted-run path entries. No parse |
| CT_Revision accepted paths/segments, revision908-930 | Only insertion/moveTo and already present content_paragraph.as_deref. It does not call physical_content_paragraph_mut or materialize a missing paragraph |
| nested_effective_segments8785-8913 | Ordered branch always returns Some(segments), even empty. Uses the preceding stored path/borrow functions and recurses through actual child Field.effective_display_field_segments. Flat-cache and cached_fields branches use current stored content/ranges. No raw-wrapper parser |
| effective_display8665 and effective_display_field_segments8691 | Preserve their actual override precedence. A Field with ordered_result cannot fall through nested_effective_segments to cached_display_field_segments. Therefore its ordered nested_cached_projection reparse branch is not newly reachable through this path |
| cached_display_field_segments8416 | Its possible nested_cached_projection call at8455 only matters to this effective-selection fallback when ordered_result=None. Under that premise nested_cached_projection8075 uses cached_run_display or direct stored string/range replacement, never its ordered field_result_paragraph_text branch |
| cached_run_display9220/field_result_content_text9211 | Stored scalar/Field cache/BREAK projections, no XML parser. Current ranges, special-character rules, properties and parent override remain unchanged |
| append_accepted_control_runs18497 and append_accepted_revision_runs18944 | Stored model traversal and content_paragraph borrow. They do not use accepted_view_projection or materialize a revision |
| accepted_view_projection19158 and append_accepted_inline_revision18790 | DIFFERENT clone/layout projection path. The latter may call physical_content_paragraph_mut. It is not called by the preceding accepted-run/effective-display chain. Do not import this layout mode into Field text projection or treat it as evidence that accepted_run reparses |

Thus no new fallible Field effective-display API or copy of its selection policy is needed. The actual text-wrapper parse edges are finite: append_accepted_text's BoundaryOwner::Wrapper at18155, append_current_run_text's simple_field_source branch at18190, and run_wrapper_paragraph_in's actual CT_P call17959. Keep the second branch even when common fields take the earlier simple-form branch. Field::form7665 can promote a retained simple source to Complex when the effective instruction contains nested operands, so declaring the fallback globally unreachable would be false.

Physical cached_result_physical_runs7608 still does no parse. cached_result_owner_projection6919 can normalize/reparse and later prepare semantic revision models, covered below. The independently unfallible accepted_view/raw-wrapper public getters retain their existing contexts and return semantics, with no upgraded Source authority.

## Concrete private projection signatures, two real consumers

Change the existing substantive text walkers rather than introduce a forwarding hierarchy:

```rust
fn append_accepted_text(
    paragraph: &CT_P,
    output: &mut String,
    field_result: bool,
    capture: Option<&ParseCaptureWork<'_>>,
) -> Result<()>;

fn append_current_run_text(
    run: &CT_R,
    output: &mut String,
    field_result: bool,
    capture: Option<&ParseCaptureWork<'_>>,
) -> Result<()>;

fn field_result_paragraph_text(
    paragraph: &CT_P,
    capture: Option<&ParseCaptureWork<'_>>,
) -> Result<String>;
```

Initial parse and checked normalization are the two actual mandatory consumers of this fallible private text path. Every recursive wrapper forwards its supplied account. Ordinary wrapper input Err retains its existing absent-result conversion. The separate Body state records new refusal independently. Preserve the current old resource checks and caught-Err/fallback order, then enforce Body state at its selected output, real publication or otherwise-successful root. Do not promote it into the old resource sink or force it ahead of an actual old escaping Result. This supersedes proposal4's immediate-propagation paragraph.

The existing private normalize_cached_result_owner_in and paragraph/control/revision normalizers receive the actual mandatory parent on the active path. True independent MODEL adapters acquire their own held entry forest once as proposal5 specifies. A supplied WordOperationWork never creates another account or capacity. Legacy unaccounted walkers remain None, while every active initial/normalization caller supplies Some(parent). Raw-wrapper calls forward the same parent beside independent optional map/work. Constructor/provenance None never erases it.

Existing public CT_P::accepted_text19044 and the separately source-proved new_result_runs7648 keep their narrow legacy policies. The previous nested_cached_projection None claim is withdrawn. Its actual ordered branch, direct cached view, refresh and both source/writer consumers now use Q1339 mandatory-parent Result bodies. The no-capture branch continues to invoke the existing run_wrapper_paragraph adapter, whose `.ok().flatten()` is current behavior. This branch never creates a capture account or Source role and never claims scoped evidence. Within these modified walkers the None branch cannot yield the newly introduced capture refusal, because it has no account and ordinary wrapper errors are converted to None at the same old location. The legacy boundary consumes only this specifically guaranteed no-account Result, rather than accepting arbitrary Err from an active scoped call. Existing signatures and panic behavior are retained. The public opaque/contextual Rust bridge is explicitly added by Q1339, not hidden as a private change.

For Some(capture), extend the existing substantive run_wrapper_paragraph_in reader by that exact borrow. Its current wrapper_resource_failure checks before/after closure remain unchanged and keep their existing old checker inputs. New selected closure growth performs Body admission before allocation. An ordinary Err-to-Ok(None) conversion remains in its old location, including a caught new Body refusal. Body sticky state prevents next selected output and otherwise-successful actual root/publication. Account does not supply a map or scoped Source. Do not add a new Body check to the old resource checker.

The walker does not change boundary_owners ordering, accepted controls/revisions, hyperlinks, Field effective-display override precedence, BREAK/specials or physical property selection. It does not use accepted_view, clone controls, flatten a Field or infer ownership from text. No second fallible EFFECTIVE selection engine is needed. That proof does not extend to direct cached selectors or refresh. Their one substantive contextual Result body follows Q1339.



Q1339-Q1348-Q1349-PROPOSAL7 and OWNED-CLOSURE7 replace the omitted direct/Native routes. This retained effective-selection proof is deliberately narrow. END reconciliation6.


Proposal7 is controlling for the complete current Native validator/layout/rendering/glossary factory and accepting-owner topology. All selected None/current metadata and map/foreign/receipt mechanisms, old error ordering, namespace units and original acceptance below remain unchanged. No Source authority follows from new numeric endpoints. END reconciliation7.


# F405 Q1330, Q1331 and Q1339 controlling accounting proposal7

NONAUTHORITATIVE scratch design remediation. Proposal5 numeric/channel policy is retained. Q1339-Q1348-Q1349-PROPOSAL7 and OWNED-CLOSURE7 provide the material direct projection/root/Native bridge correction. Previous images remain immutable. No independent approval is claimed.

## Decisions and distinct units

Retain F352's normative MODEL envelope exactly: N <= checked K*B_model, K=W_NS.len()+64. B_model is the actual held raw XML and stored namespace-context slots in the genuine entry forest, counted once per actual immutable owner/storage slot. It excludes normalization allowances, output lengths, historical counters, scalar replacement text, generated candidate records, maps and Source receipts. A child or derived reparse never acquires another forest. No existing normalization allowance is used as capture_limit. NormalizedOutputWork remains wholly unchanged, including allowance, emitted and refused. WordOperationWork::resource_refused at text.rs4522 retains its exact inputs and statement order.

Retain the selected independent XML-root domain separately. Its already accepted OriginalCaptureWork needed and actual capture allowance are retained at their genuine producer, document.rs8921/9300, without another scan. Scoped roots use their existing actually registered union and prospective commit relation. No MODEL acquisition silently replaces an XML-root baseline. Checked wrappers retain only their actually selected legacy numeric ceiling, without claiming the reconstructed wrapper is Original input. An inherited constructor or generated reparse has no authority to become a root in any domain.

Keep two distinct demands. Initial main Body opaque-record framing/attributes/local declarations join the existing initial capture fold, before their reached allocations. The independently derived50/38/36 record sizes remain actual capture observations. They are not charged a second time as namespace insertion. The old record/raw/copy/model/normalization/output guards retain their units and checks. The new cumulative N counts actual selected namespace chunks at reached Body closure outputs, including the five inherited CommonBody routes and the approved new contextual raw-publication bridge's physical declaration insertions. The latter is the already proposed recursive writer scope, not an input-credit extension. Its27/25 example remains52 namespace bytes, distinct from old normalized emitted increments44/69. Repeated, overwritten and failed reached physical closures retain their N charge. Unvisited closures contribute nothing. No refund or cancellation by a retained model count.

Every actual new main Body record producer must retain its preallocation record admission. The record writer must not reuse a namespace-only N invoice as proof that its framing, attribute metadata or raw payload is admitted. Conversely an old record admission is not proof that a newly inserted declaration was covered. Numeric observers report both components independently. This corrects proposal4's unqualified full-record debit against the namespace scalar.

## Concrete separate state and synchronous borrow

Use this retained private state in existing document.rs. The public opaque owner-or-borrow representation, factories and contextual methods are defined exactly in Q1339-Q1348-Q1349-PROPOSAL7 below. No current callable is claimed:

```rust
pub(crate) struct ParseCaptureState {
    capture_baseline: usize,
    capture_limit: usize,
    namespace_spent: usize,
    refused: bool,
}
pub(crate) struct WordParseContext<'account, 'src> {
    pub(crate) cursor: Option<ControlSourceCursor<'src>>,
    pub(crate) capture: &'account ParseCaptureWork<'account>,
}
```

All state fields are private. MODEL seeds baseline0, limit checked K*B_model, spent0/refusedfalse. XML roots seed their actual accepted baseline and limit. Genuine independent Scoped registration updates only its prospective checked baseline/limit after old checks and successful old commit, retaining spent/refused. The explicit proposal7 inherited-MODEL constructor instead retains its actual original MODEL Body state without a Scoped capacity update, while all old Source registration checks remain independent. It never renews N on read/reclassification/repeat/finish. The mutex is a separate Body channel, not the normalized-output mutex or Field origin registry. An opaque work owns the independent stack Mutex, privately borrows an initial-XML Mutex, or retains the existing scoped identity Arc as Q1339 specifies. No separate account Arc allocation, work-derived capacity, Cell behind a released lock or self-reference is selected.

admit locks only to inspect poison/sticky state, calculate checked baseline+spent+additional against capture_limit and commit spent or refusal. Drop the lock before returning an error, invoking a registry, allocating XML, interpreting another owner or recursing. Successful additional0 still checks poison/refusal before the selected output copy/borrowed publication. On arithmetic or limit refusal set only this Body refused field. A poisoned mutex never yields trusted counters and cannot be recovered by clearing poison. Both admit and finish return the selected direct diagnostics: InvalidValue("Body raw namespace output exceeds admitted source work") or InvalidValue("Body raw namespace accounting state unavailable"). Do not record either in the old Field source-resource sink. Poison does not require an Error payload cache, state reset, second flag in old work or text-based classifier.

finish checks this same channel without changing counters. It is called at an independent accepting root or actual publication boundary, never at every inherited return. A consumed map receipt finish remains a DIFFERENT existing output-ledger operation with its selected mapping cause. Neither finish substitutes for the other.

## Held-input acquisition, exact storage and visibility

Extend the existing document.rs WordOwner neighborhood with one separate concrete borrowed storage walk. Do not change WordOwner::resource_children, its old depth arithmetic or its old error order. That walk omits raw/property/math storage and allocates temporary child vectors, so it cannot be relabeled as B_model.

The proposed substantive entry is `acquire_model_capture(input: &[HeldModelInput<'_>]) -> Result<Mutex<ParseCaptureState>>`. HeldModelInput is a finite borrowed enum for WordOwner, CT_Document, CT_GlossaryDocument, CT_DocPart, CT_Comments, CT_Footnotes, CT_HdrFtr, instruction argument/switch slices and supplied Run slices. WordOwner covers Body/Paragraph/Run/Control/Table/Row/Cell/Field/Revision/Drawing/Anchor. No emitted bytes or scalar replacement string is an input variant. Initializers use fixed borrowed arrays where possible, not a cloned forest. Empty supplied runs still retain the original Field root. FieldInstruction construction uses its actual argument and switch slices before moving them, not a future Field that does not yet exist.

The complete raw/context classification is the existing F352 model-byte-slots CONTRACT plus model-leaf-math-slots CONTRACT, revalidated against the current declarations in SOURCE-BINDINGS5.json. Select their finite mixed-bag rule: count name.len()+value.len only when the stored name is exactly xmlns or starts with xmlns:. This is lexical stored-slot measurement, including malformed-looking xmlns: and xmlns:a:b, not validation, resolution or namespace authority. Do not count XMLNS:x, x:xmlns, xmlnsfoo or ordinary attributes. Dedicated context String/prefix-URI slots count their actual stored byte lengths, without unescaping or normalizing them. Raw Vec lengths count current payload length, not capacity or future serialized size.

Exact families and successors:

- Field current instruction nested arguments/switches, all cached_fields, simple/typed/parsed cached runs and every current/comment/source alternative. The shared FieldSource New/Parsed variants include original nested programs, cached runs/segment properties, Parsed raw_xml and actual word_prefixes. Ordered result visits actual shared paragraph plus its independently shared normalized_xml blob once. The shared FieldRunSpan visits every held run, not just its emitted selected interval. Scalar instruction/cache/default strings, checked source-size summaries, pending_payload_source_bytes, maps, source/owner IDs and receipts give zero capacity.
- Run extra_xml, properties, actual Field and Drawing children and all alt_drawings. Paragraph extra_xml, properties, runs, controls, revisions, equations, ruby and hyperlink extra_xml/lexical namespace bags. Body proposed root_attributes and RawXml plus every held typed child and final section. Count separately retained typed/raw/layout alternatives even when a later writer chooses one.
- Control private RootSlot::Raw, raw content, both prefix vectors, inline source raw/original runs, both pending-edit buffers, property raw slots/type children/context, namespace-spelled mixed bags and every typed content/revision. Revision raw_xml/parse_word_prefixes, stored runs, shared paragraph, nested revisions and all prior run/paragraph/table/section property alternatives. Revision read_context/maps/Weak registry confer no MODEL storage credit.
- Table/Row/Cell raw children, grid-change and property-exception records, all properties/grids/controls/children. Run/paragraph/table/section properties visit every raw/revision/numbering record and actual context, borders, shading, font/color/language namespace bags, fit-text/EastAsian/frame/numbering leaves, revisions and their prior properties. Section visits both note-property raw vectors, page-number raw_xml, page borders, line numbering, paper source, document grid and change. Border source_xml and lexical xmlns bags count. Scalar rel IDs and page-number insertion-name/reserved-prefix byte caches do not.
- Drawing inline and anchor raw_xml, anchor source_namespace_bindings, both shape.text and shape.text_body alternatives. Ruby and RubyPr raw_xml, ruby runs and properties. Pure scalar drawing IDs/labels, formatting values, border colors and note/reference values give zero capacity and never cause external part traversal.
- OfficeMath visits every private Preservation raw_children/property_raw_children and modeled-child raw/bindings, inherited_bindings and lexical xmlns attribute entries. All13 MathExpression variants and every stored argument remain included: Run/properties, Fraction numerator/denominator, Subscript/Superscript, SubSuperscript/PreSubSuperscript, Radical degree/base even hidden, Matrix properties/rows/cells, Lower/UpperLimit, Nary base/sub/sup even hidden, Delimiter every argument and Accent base. MathArgument, MathParagraphProperties, MathRunProperties and each concrete expression's own Preservation are visited. ParsedElement and emission Property recipes are transient and excluded. No global math-settings edge is invented.
- Genuine document/part roots include only their actual held raw/context slots and contained owners. A Body root does not acquire CT_Document root attributes, settings, glossary or other package parts by name. Glossary root visits its actual raw_xml, each current and original Body, actual wrapper/property retained storage and children once. Notes/comments/header/footer roots visit their actually held raw/context and bodies. A single-part root never traverses relationships for credit.

Deduplicate by concrete owner kind plus address of the actual immutable borrowed owner. Raw slots use that owner plus member discriminator/index, not Vec data pointer or byte equality. Dedicated context strings use their actual storage slot. Enter shared FieldSource and span Arc allocations once. Independently shared normalized_xml uses its OWN Arc<Vec<u8>> identity, not its enclosing Field/paragraph key. Equal separate allocations count separately. Empty slots count0 without relying on a dangling buffer pointer. Active versus completed owners distinguish a genuine back-edge from a repeated completed shared owner. An active cycle is a new acquisition failure at the selected frontier, not a fabricated old depth error.

Use an iterative Enter/Finish stack and fallible reserve BEFORE every new stack/set entry. The same owner table covers private storage nodes. No infallible resource_children Vec, semantic getter, XML parser, normalized projection, model clone, output serializer or extra whole-input scan is called to acquire capacity. Costs are O(V+E+S) observations and O(V+S) metadata with actual maximum frontier, where S is actual storage slots. Every visited entry, reserved metadata, raw/context sum and overflow is observable in LOCAL. Metadata failure grants no capacity and occurs at this selected new acquisition frontier. Checked sum/multiply overflow returns the selected Body resource diagnostic. Fallible metadata growth or a detected active storage back-edge returns the selected Body state-unavailable diagnostic, not a fabricated old depth/source error. No old sink is updated. On success drop ALL visited tables/frontier/forest borrows and retain only the numeric mutex state. Candidate allocation and mutation can then proceed without retaining old input borrows.

Private visibility is explicit. Proposed HeldModelAcquisition::enqueue(HeldModelNode), raw_slot(owner,member,index,&[u8]) and context_slot(owner,member,index,&str) do substantive checked deduplication/scheduling/summation. HeldModelNode is a finite borrowed enum for the listed concrete owner/property/storage states, not a trait/generic visitor. Text owns substantive private collect_held_input implementations for Field/FieldSource/FieldRunSpan and cached-segment properties. FieldSource and FieldRunSpan become crate-private only as needed to name their borrowed node variants, with private fields unchanged. Control and Revision implement their private-storage collection in their existing files. Public property/border/ruby fields are observed by the central fold without editing borders.rs or ruby.rs.

Math is the real scope delta: its private Preservation has no byte-storage accessor. Add one crate-private substantive math::collect_held_input<'a>(node: MathHeldNode<'a>, acquisition: &mut HeldModelAcquisition<'a>) -> Result<()> in EXISTING math.rs. MathHeldNode is the finite borrowed enum for OfficeMath, CT_OMath, CT_OMathPara, MathExpression, MathArgument, MathRunProperties, MathParagraphProperties and MathMatrixRow. The substantive match reads each actual private Preservation, records its slots and queues actual typed successors onto the SAME central iterative frontier. No recursive math call or second visited ledger is used. It schedules all thirteen expression variants and shares acquisition owner/slot accounting. It does not serialize or reparse math. Both Inline and Display plus their real nested variants use it. This adds math.rs to the prior fourteen-file lower union, making FIFTEEN existing lower files. The earlier fourteen-file assertion is superseded only for this necessary storage proof. No new product file/module/public API/trait/generic/flag. This material private scope expansion requires full review and Root adoption, not silent implementation.

## Exact private acquisition protocol

The following proposed signatures close the earlier visibility and fallible-child-enumeration interface. They are implemented only after separate approval, in the existing document/text/math/control/revision/glossary files. No currently available method is implied.

```rust
pub(crate) enum HeldModelStep<'a> {
    Enter(HeldModelNode<'a>),
    Finish((u16, usize)),
}
pub(crate) struct HeldModelAcquisition<'a> {
    pending: Vec<HeldModelStep<'a>>,
    owners: std::collections::HashMap<(u16, usize), bool>,
    slots: std::collections::HashSet<((u16, usize), u16, usize)>,
    bytes: usize,
}
impl<'a> HeldModelAcquisition<'a> {
    pub(crate) fn enqueue(&mut self, node: HeldModelNode<'a>) -> Result<()>;
    pub(crate) fn raw_slot(
        &mut self, owner: (u16, usize), member: u16, index: usize, raw: &[u8],
    ) -> Result<()>;
    pub(crate) fn context_slot(
        &mut self, owner: (u16, usize), member: u16, index: usize, text: &str,
    ) -> Result<()>;
}
```

owners uses false for Active and true for Complete. Enter checks existing state, fallibly reserves/inserts Active and schedules Finish BEFORE its actual child's enqueue operations. Thus queued siblings are not prematurely Active. Finish marks Complete. Both slot methods reserve before inserting a previously unseen concrete member/index and checked-add its actual length only on first insertion. The methods do not resolve semantic names. Local member discriminants distinguish raw/context slots and every concrete vector family. SharedRaw is a concrete node holding the actual Arc<Vec<u8>> borrow, with its owner key taken from Arc::as_ptr and one raw slot. No independent blob credit is inferred from a scalar size or source range.

HeldModelNode is finite: WordOwner, actual Document/Glossary/DocPart/Comments/Footnotes/HdrFtr roots, instruction argument/switch slice, supplied Run slice, text's FieldHeldNode for actual FieldSource/FieldRunSpan, actual run/paragraph/section/table/row/cell property records and public border/shading/frame/ruby/hyperlink leaves, SharedRaw, and math::MathHeldNode. Include every leaf family listed above, rather than a generic serializer callback. text::collect_field_held_input handles its actual private source/span/node storage and queues real instruction/run/property/shared paragraph/blob successors. Control/Revision/Glossary root collection is substantive inside their actual privacy boundary. Public property leaves can be read centrally. Math's one concrete dispatcher is required because its private preservation is inaccessible centrally. No trait, dyn callback or generic type parameter is added.

All collection method borrows tie the input node lifetime to HeldModelAcquisition's pending lifetime, explicitly `<'a>(node: Node<'a>, acquisition: &mut HeldModelAcquisition<'a>)`. They never enqueue a local temporary or returned normalized projection. Immutable input forest owns every queued reference until acquisition finishes and all metadata drops. Mutable work/candidate creation occurs only afterward. Fallible scheduling does not call an old semantic getter to build a child Vec. These are real mandatory consumers of raw/context observation, not a wrapper which only forwards. Existing old admission checks remain separate.

## Root creators, earliest acquisition and finalization

A WordOperationWork is not an accounting owner. A private `_in` called under a parent receives that parent's mandatory borrow, even with cursor=None, map=None, constructors=None, scoped=false or no emission. No helper chooses a budget from an available work handle. Retain only the narrowly source-proved legacy String/Option paths. Direct public cached-display views and unit refresh follow the explicit Q1339 whole-Field creator/fallback policy. Their contextual Result bodies and actual Native/HTML consumers share the real parent. None legacy never upgrades to Scoped or MODEL authority. All independent MODEL serializers and checked edits that reach the new publication mechanism, however, acquire their genuine entry forest, rather than using the old proposal2 blanket public-serializer capture=None rule.

| Actual entry/caller | Selected creator/frontier and complete same-owner route |
|---|---|
| Field::from_instruction text6670 and FieldInstruction::new8965 | Acquire once from actual instruction argument/switch Fields AND supplied cached runs before the first nested attachment validation. Current new validates nested Fields BEFORE validate_authored_instruction_parts, so acquisition is before those unvisited guards, as the normative policy permits. A private substantive new_in body receives parent. Field constructor uses it rather than reseeding via public new. Simple-form check, cached validation, source construction and all old Results retain their order. Finish before returned Field/Instruction |
| from_legacy_form6713 | Preserve actual authoring validation and parts extraction first. Actual supplied operands are scalar-only here, so the new forest has no fabricated generated-run bytes. One zero-capacity owner passes through private instruction/Field construction and final attachment validation. Generated candidate fields/runs do not renew it. Finish before return |
| set_cached_runs6734 and checked replacement6741 | Preserve locked guard. At actual cached-run validation-root scope, acquire original Field PLUS every supplied Run once, even empty. Existing validator becomes `(runs, root: Option<&Field>, parent: Option<&ParseCaptureWork>) -> Result<(usize, Option<ParseCaptureWork<'static>>)>`: genuine setter rootSome/parentNone acquires, inherited rootNone/parentSome does not. Constructor already has parent. Retain all five actual validation callers. Move returned state, after scope/borrows drop, into outer stack owner with spent/refused unchanged. Old model_field creation remains later. All writers, generated CT_P parse and normalization inherit. Finish before actual self install |
| comment-range setter6805 | Keep range validation, empty delegation, old work and ordered locked check in their actual order. Nonempty actual validator acquires original Field+runs at its correct scope. Nonordered checked replacement inherits that root, never acquires twice. Empty ranges delegate once. Both actual install routes finish after old Results |
| validate_for_attachment7686 | Keep old admit_word_model and normalization_work_budget prefix. Acquire whole held Field before first nested attachment validation. A substantive private validate_for_attachment_in(parent) keeps all recursive child/cache validations on the same owner. No public adapter recursion |
| cached_result_owner_projection6919 | Absent ordered_result returns its old None. Preserve model/work budget/old work prefix. Acquire whole held Field before plan predicate, candidate normalization/copy and semantic revision prepare. Finalize after actual old Result and before returned projection |
| normalize_cached_result_owner6971 and ordered_normalization_plan6998 | Preserve absent ordered owner, admit_word_model then normalization_work_budget exactly. At THAT existing plan seam acquire MODEL capacity from whole original Field before display predicate/validation, using no work allowance. Proposed plan signature `ordered_normalization_plan(parent: Option<&ParseCaptureWork>) -> Result<(Option<OrderedNormalizationPlan>, Option<ParseCaptureWork<'static>>)>` returns owned state independently of optional plan. Plan's existing work field remains its old normalization bound. No new capture field/allowance is stored in NormalizedOutputWork. No-plan finishes before pending=false. Plan path preserves later old model_field position, borrows moved root state across normalized_from_plan, finishes before self install. Inherited path returns no new owner and never finalizes the parent |
| source_replacement8545, detached_source8568 and legacy setter8622 | Preserve nonparsed/no-span/validation/missing-form guards respectively. Acquire actual whole Field once before first charged publication/candidate. Scalar value gives no bytes. Forward existing parent through substantive source/write/span paths. Finish after old Result before Some/no-op success or install |
| CT_P whole/content writers and standalone CT_R writer | Acquire whole Paragraph/Run at true public adapter after its already reached old prefix, before substantive emission. Nested validator/control/table writers invoke contextual cores directly, not independent facades. Seven-input run writer replaces its actual capture operand with the substantive existing-capture plus Body-parent context. Seven-input paragraph cores group role/original/emission/capture in PropertyReplayContext. Old work remains separate mutable operand. No eighth argument |
| Table/Row/Cell/Control standalone writers | Actual entire held owner, not writer_field_roots alone. Keep old work/depth/root/resource checks in order. Child `_in` receives same parent. Root finalizes actual writer Result. Arbitrary external Writer may contain partial old bytes on failure, with no rollback promise |
| public inline control field projections/setter | Whole held control once at public projection/edit boundary, preserving preflight and false/no-op guards. Private inline_runs_as_paragraph_in/normalizers/write adapters inherit. Candidate-only mutation is not caller publication. Finalize before root Vec/true/false success or self install, preserving reached old Err |
| Revision edit/refresh | Whole held original Revision plus any explicitly supplied replacement runs before callback/first charged work. Preserve kind/namespace guards. Arbitrary callback-captured data supplies no credit. Pass parent through actual edit context, refresh, contextual physical materializer and semantic prepare regardless of scoped flag. Candidate changes remain local. Finalize before outer install, not only late refresh work creation |
| Paragraph replacement and detached-spans batch | Whole held Paragraph once before first span writer, not per field_span. Private detached span has no independent seed. Keep actual source-scope/slot errors. Caller-visible output pushes after Body refusal are withheld, while existing local candidate replacements/count needed by old validation continue. Old later Err is retained. Prior completed pushes are not rolled back. Finish at true root success |
| CT_Document/Body/Glossary/Comments/Footnotes/HdrFtr standalone serialization | Actual entire selected held root forest, including its stored raw/context alternatives and current Body record. Root scope/depth/physical owner checks remain in order. Nested part/body/item/section/property writers share parent. Tracked Native/scoped callers supply their real parent and never re-enter independent facade acquisition. No relationship-based forest extension |
| Initial XML roots and child readers | Retain admitted baseline/limit exactly at OriginalCaptureWork producer. Start/Empty main Body record fold before allocation. WordParseContext forwards through simple/complex Field, revision, drawing/textbox, table/SDT/hyperlink and part readers. Specialized old local admission remains but creates no independent owner |
| Scoped operation read/repeat/copy/finish | Existing identity allocation becomes WordOperationIdentity containing the separate Body mutex. ScopedWordSource operation Arc and actual Field/template Weak anchors migrate consistently from unit identity to this same concrete identity. Ptr equality remains its old membership test, not capacity. Clone ONLY this existing Arc into a local before mutable operation/work call, then borrow its Body state synchronously. No new Arc backing ledger or borrow into mutable self |

Standalone plan tuple is a necessary change from proposal4's plan.capture choice. It keeps state alive even with None plan, without creating a lifetime dependent on mutable work or renewing it at model_field. All recursive normalizers receive mandatory parent explicitly. The existing public signatures remain, with the explicitly material Q1339 Rust work/contextual-method API additions and unchanged selected Body field source break. Scalar instruction/order validation and every old local check remain independently required.

## Separate Body channel, old-result priority and publication

Do NOT insert new Body checks before existing old resource_refused, registry checks or optional fallback dispatches. At a reached selected writer, admit before that output grows. Its direct Err can follow the existing call's ordinary ? or catch path. An optional parser's existing Err->raw/None fallback remains exactly where it is. The new Body refusal may therefore be swallowed there, but its actual owner remains sticky. Do not convert that refusal into old Field resource_refused or force immediate propagation before an old escaping Result that the selected policy retains. No branch classifies an Error by message.

The genuine independent root stores its real result. If it is Err(old), return that actual reached error unchanged without invoking a success finalizer that could replace it. If it is Ok(value), drop active writers/receipts/borrows, finish the separate Body state, then return value or its selected Body error. This is an inline boundary schema, not a new generic wrapper API. Result<Option/bool> preserves ordinary None/false and old errors when no Body refusal exists, but otherwise-successful acceptance may not escape a pending Body refusal. Legacy public no-account String projection remains unchanged and is not used as an accounted shortcut.

Any subsequent SELECTED Body output, including zero-insertion/borrowed output, checks the same sticky state and refuses before its affected allocation/publication. Old validation/cleanup and nonselected allocations may still occur under old guards. No blanket no-later-allocation claim or transaction rollback is made. A caught constructor input error alone never poisons Body state. Missing correspondence/old resource errors keep actual prior sinks and causes, not Body classification.

Mutable install gates are before actual caller-visible Field/control/revision/Body assignment, scoped Source/read-map/extra-fact publication, template splice/receiver/package commit and any external replacement-vector append. Preserve old local candidate work and its Results before each otherwise-successful boundary. A root may not invent Ok, None or false just because an install was withheld. Existing mutation is not globally rolled back. Callback side effects already performed are not retrospectively atomic. Direct arbitrary Writer APIs still may leave old partial output and return Err. Semantic candidate edits and internal buffers needed for later old checking remain local and real. Only genuine external publication is gated.

Poison handling is independent even on retry. A poisoned Body owner returns its selected unavailable cause at a selected output or successful finalizer without reading poisoned counters. An old escaping Err still wins if already reached through its old path. The old output/registry owner is neither poisoned nor reset by Body poison. A separate fresh independent operation gets its own real acquisition, not a reset of the failed operation's owner. Shared scoped retry retains the same poison/refusal and cannot renew capacity by Source cloning or reclassification.

## All reached parser/emission joins

Retain proposal4's source-proved stored-only accepted_run/effective-segment census. No new fallible EFFECTIVE-display getter is selected. The distinct DIRECT cached selector and refresh receive the substantive contextual Result bodies in Q1339. Existing append_accepted_text, append_current_run_text and field_result_paragraph_text gain the explicit optional borrowed account in their substantive bodies. Active parse/normalization callers supply Some. Only the specifically retained legacy adapters supply None and keep their old .ok/.flatten semantics. Direct cached views, unit refresh and every inherited active caller use their actual Q1339 parent. The DIFFERENCE from proposal4 is that a caught accounted wrapper Err is not forcibly promoted before the selected old fallback/old Result. The sticky owner, next selected output and true success/publication finalizers enforce refusal.

Run wrapper actual parse, SDT optional projection, Drawing alternate-content/final constructor and revision optional semantic projection retain each existing stored Result, old checker and fallback order. No catch swallows an old namespace/parser/attribute/arithmetic/Source error that currently escapes. No new refusal diagnostic is passed into WordFieldInput resource registry. Initial reader, checked Field normalization and actual parented publication are real mandatory consumers. Child contexts may replace/rebind cursor/map but never replace their account.

All substantive physical producers remain covered: main root record and foreign-alias second record. Raw namespace declaration closure, foreign Word override and retained-root closure. actual simple-result/revision/wrapper/hyperlink/SDT/textbox parse. typed Body/Paragraph/Run/Control/Table/Cell/Row/property/section/revision/raw publication. tracked Glossary raw/map output. Context None never erases a supplied Body account. Mapped transport and newly inserted generated intervals follow Q1326's returned maps and consumed receipts exactly. Initial record admission, old normalized output and new namespace invoices remain three separate units.

The same current14 lower files from publication proposal2 are retained: document,text,drawing,revision,content_control,table,comments,footnotes,header_footer,placeholder,glossary,properties,paragraph_properties,run_properties. Add only math.rs for complete held storage, giving15. The old Native/template/field/comparison/layout/construction/test/HLD worklist remains, with no unrelated product change. Explicit CT_Body constructors/patterns, Clone/Eq/frame swaps/proved-document cache/rollback/rich merge must still include current metadata. None/Some/replacement/deletion, genuine wrapper versus main owner and original versus destination scope all retain Q1325/Q1326's exact rules.

## Finite channel/capacity controls and qualification

All literals are prospective independently fixed inputs. Record actual enum/cause and first frontier, never classify101 automatically. The existing21 selectors/configurations remain the finite carrier list. Add the following rows INSIDE its existing document capture-demand, text raw-publication, Native first-errors and source-work/sticky bodies, not another binary or invented selector.

| Row | Exact independent result and observations |
|---|---|
| Held MODEL storage arithmetic | Separate owned raw `<x:a/>` and `<x:b/>` slots each6, dedicated context prefix a plus URI urn:k gives6, B18 and K124 gives2232. A same shared blob referenced twice contributes6 once. Two separately owned equal6-byte vectors contribute12. Nonnamespace bag x:note ignored. xmlns:a=urn:k contributes7+5=12. Scalar replacement and normalization allowance changes contribute0. These scalar slot fixtures validate only the acquisition primitive, not public support |
| Real original Field plus replacement forest | Actual retained FieldSource raw/context, all typed/source cached alternatives, ordered paragraph, normalized Arc blob, shared span, replacement runs and their property revision/math slots each appear in actual acquisition ledger once. Independently sum literal storage before operation. Empty replacement retains original Field storage. Never derive B from later output or work allowance |
| Math/mixed/retired alternatives | Real nested fraction/radical/matrix and preserved raw+typed children, hidden arguments and mixed namespace bags. Original and changed scalar text do not change B. Duplicated raw/context slots do. malformed xmlns-looking stored name is counted lexically then still encounters its exact old writer error. Actual owner/slot visits and fallible metadata allocations are observed |
| Capacity distinction | Keep MODEL raw/context entry bytes fixed while independently changing cached scalar text/normalization allowance. B/limit remain unchanged. Conversely change held raw/context with same old output allowance and verify selected limit follows actual B. Actual N below/equal/above bound has exact success/refusal with no output credit. Private limit lowering is only a mechanical admission sensitivity, never a default-budget public RED |
| Distinct zero capacity | Genuine scalar-only model forest has B0 and accepts zero new namespace demand. Actual positive namespace demand refuses before affected growth. It receives no generated-run/output credit. All old scalar/model guards still execute in their old order |
| New refusal versus old escaping Result | Reach actual selected Body reservation refusal inside optional constructor, keep its existing catch/fallback, then reach an independently frozen later old malformed extent/namespace/Field result. Return exact old escaping enum/cause. Body remains refused. Record old resource_refused and all old sink inputs before/after unchanged |
| Swallowed refusal then otherwise successful root | Same actual catch with no later old error. Root finalizer returns selected Body diagnostic before accepted model/read-map/Source/edit publication. The optional None/raw result itself does not claim an escaping Body error |
| Ordinary optional input Err | Old parser error with no Body reservation failure keeps its original fallback and root behavior. Body spent/refused unchanged. Do not classify ordinary InvalidValue as Resource |
| Next selected output after refusal | Same owner attempts a zero-insertion closure and a positive declaration closure. Both refuse before their affected output growth, counters not renewed. Old cleanup/nonselected allocation observations remain honest |
| Body poison versus old sink | Poison only actual private Body mutex through an ordinary test panic/catch inside existing module. New output/otherwise-Ok finish returns unavailable cause, no poisoned counters trusted. Existing work.resource_refused and origin/output ledger poison state remain unchanged. A reached old Err retains priority. No production poison recovery |
| Mutation boundary | Field/control/revision candidate and template scoped import each encounter real swallowed Body refusal. Preserve actual old later Result/callback order, withhold receiver/install/Source/read-map publication. Later old Err remains exact. Previously completed old side effects are observed separately, not declared whole atomic |
| Fresh and shared retry | Fresh independent real root reacquires its own forest and valid operation succeeds. Same scoped owner retry, derived/reclassified Source and repeated output remain sticky without new capacity. Capacity and identity counter are not fabricated from equal bytes |
| Plan/no-plan | Actual standalone normalization owns acquired state before its first display predicate, returns it even with None plan and checks before pending=false. Real candidate/work creation stays later. Inherited branch charges the actual supplied parent, not a default view over work. Parent old output allowance changes cannot reset new spent |
| Drawing attempts and late errors | Keep T raw37/closed108/new namespace71, two reached attempts74/216/142/calls2 and B raw80/closed151 with exact integer cause. Constructor Unknown/failure leaves typed outcomes truthful. Initial admission still precedes dispatch. Physical overwritten/failed captures remain charged. Unvisited future Body receives no demand |
| Main record and output separation | Main record50/38/36, actual alias second record and actual namespace expansion each observed in their proper admitted component, not double-debited as N. Real corresponding producer must refuse before growth when its own actual bound fails. Declaration-only Some is nonzero record capture |
| Raw map/channel union | Preserve actual Word map and genuine admitted Original-map controls, per-raw foreign27 then retained25, exact offsets/returned maps and old emitted44/69. Body refusal cannot mutate old output allowance/refused. Wrong sink/map/consumed receipt retains its owning error. Body finish cannot substitute for mapped receipt finish |

Freeze actual complete constructed XML, storage-slot input ledger, independent sums and expected old callable results before the implementation OLD run. Current source-derived T metrics and illustrative storage arithmetic are not runtime evidence. Real setup/admission failure stops that row before any support claim. Do not invoke a discarded historical controller or force a Source. Original core/C/S1/S2, T1-T12/A1-A12, original18 plus3 selectors and all current LOCAL remain mandatory. Original F352A1-A9/futureF339A6, F338A3 and F362 provider/terminal gates remain separate, never shifted to final acceptance to break a causal loop.

Every old physical reader/value/attribute iterator/pool/namespace/model/copy/normalization/strict/Source/map/currentness/registration/repeat/finish error retains its actual order. New acquisition itself is a disclosed early Resource boundary at its selected real entry frontier. New closure refusal is at its actual preallocation frontier and can be caught by old optional flow. There is no promise of complete early prediction or chronological precedence of every new refusal over every later old error. Full LOCAL requires these distinctions, actual storage/dispatch/allocation/map/work counters and meaningful sensitivities/restoration. Full implementation microscope, strict/static/HLD/integration and all installed/native/Word/schema/hash49/resource/RSS/SemVer/release-facing source-break/full riders remain unearned. END proposal5.




# F405 proposal7, actual accepting parents and held forests

NONAUTHORITATIVE normal scratch design remediation. This author wrote full contract pass3, not proposals2 through6. This is now authoring, not independent assessment. Pass3 remains unchanged. A different full pass4 and Root adoption must precede source application. No implementation or runtime is claimed.

This contract supersedes proposal6's incomplete Native preflight/layout table, preparation-only rendering root and for_document operands. It preserves the selected numeric/channel, Body currentness, None/map and all original/local/final contracts. Concrete interfaces below are proposed, not current APIs. Earlier images remain immutable. The complete proposed image preserves the latest sole canonical draft byte-for-byte as its prefix.

## Controlling invariants retained

B_model is actual held raw XML and stored namespace-context storage in the genuine input forest, once per actual owner and storage slot. K remains W_NS.len()+64. New cumulative namespace output N remains bounded by checked K*B_model, with no scalar/output/normalization allowance/history credit. MODEL, genuine independent XML and independent Scoped entry domains retain their selected different initializers. A derived reparse or child operation cannot become another independent root. Old admission/model/depth/copy/normalization/output/source/map/registration limits remain independent.

Body owns its separate short-lock sticky state. Neither NormalizedOutputWork nor the old Field sink gains a new input. Ordinary catches and actual old escaping Results stay in order. An otherwise-successful real acceptance and every subsequent selected output, including zero-insertion output, check the same Body owner. No poison recovery, reset, error-text classifier, guessed parent, TLS, Source grant, generated enrollment or new numeric quota is selected. Public legacy effective-display/accepted-text paths retain their narrowly proved policies. Direct cached views and unit refresh retain their selected whole-empty/no-coupled-update compatibility frontiers.

## Exact owned work and public factory operands

Retain the opaque owner-or-borrow ParseCaptureWork representation from6: Owned(Mutex<State>), Borrowed(&Mutex<State>) and Scoped(Arc<WordOperationIdentity>). Its fields remain private. No Clone/Default/reset/admission/limit setter becomes public. The unchanged seven substantive Field contextual methods continue taking a mandatory work borrow. finish reads the same sticky channel without refund or renewal.

Replace the proposed for_document signature with this concrete five-input factory, in existing lower document.rs:

```rust
pub fn for_document(
    document: &CT_Document,
    footnotes: Option<&CT_Footnotes>,
    comments: Option<&CT_Comments>,
    glossary: Option<&CT_GlossaryDocument>,
    story_parts: &[&std::sync::Arc<Vec<u8>>],
) -> Result<ParseCaptureWork<'static>>;
```

Every actual typed glossary root, each docPart current/original Body, its retained wrapper/property/source alternatives and Math/raw/context leaves enter the existing finite acquisition on the SAME ledger as document/notes/comments. A separately held actual OPC payload may be another real storage slot. It is not a substitute for current typed storage or permission to serialize a model for capacity. No absent glossary is guessed from a part name. Actual shared Source/span/paragraph/normalized blob allocation identity and per-owner slots still deduplicate. Equal separately owned storage still counts separately.

Add one concrete public lower factory for standalone layout, measurement/sequence and actual public detached-table layout:

```rust
pub fn for_layout(
    document: &CT_Document,
    notes: [Option<&CT_Footnotes>; 2],
    headers_footers: &[&CT_HdrFtr],
    story_bodies: &[&CT_Body],
    detached_paragraph: Option<&CT_P>,
    detached_content: Option<&BodyContent>,
    detached_table: Option<&CT_Tbl>,
) -> Result<ParseCaptureWork<'static>>;
```

The actual LayoutInput forest has document, both note streams, every actual stored header/footer projection and every current story_bodies value. Its owned raw/typed alternatives are real held slots even where a later branch chooses one. A standalone layout_paragraph or measure_content also supplies the actual detached owner if it is not already in that forest. Public table::layout_table additionally supplies its actual borrowed detached CT_Tbl through the seventh factory operand as selected by Q1354 proposal8. Owner/slot deduplication handles the same physical owner supplied twice. Detached current content is an explicit real borrowed operand, never reconstructed from a width/path or output. Scalar layout values, images, chart/font data, computed sequence snapshots, result fragments and prepared clones supply0 Body capacity. The private finite acquisition gains an actual borrowed BodyContent node for detached content: dispatch its actual Paragraph/Table/Control/RawXml variant, record a raw slot only from that actual RawXml member and enqueue typed owners on the same frontier. No temporary Body wrapper or cloned child is constructed. No new public LayoutInput field or lifetime parameter is selected.

Both factories call the substantive fallible acquisition, not serializers/getters. Their borrowed arrays/vectors reserve metadata fallibly. All immutable acquisition borrows and scheduling state drop before candidate mutation. Existing fifteen lower files, including math's private Preservation dispatcher and all13 variants, remain the storage/read/write union. No file/module/trait/feature is added to lower.

## Native forest selection and validator ownership

Native field_body_work becomes the genuine document operation factory with explicit private `scope: NativeBodyInputScope`, and includes self.glossary.as_deref. The concrete private enum is `FieldStories`, `Staging` and `Template`, selected by the three actual named root families below, never by map/work/model presence. Only this creator uses it. An inherited Some parent cannot use scope to change its limit. It borrows current document, footnotes, comments and glossary, plus actual existing OPC Arc slots selected by the particular old consumer. Normal field/evaluation uses field_story_parts/referenced_header_footer_parts selections. Staging/save uses the existing selected Word part/source inventory consumed by staging, not an invented whole-package traversal. Template render includes the actual held XML source-part slots passed to its existing template input constructor and the same typed roots. Non-XML binary media/data is excluded from MODEL raw-XML measurement. These selections are made from the actual current package/member operands and existing semantic part classification, with fallible metadata growth and no XML parse/namespace inference. No relationship name itself earns bytes. No copied Vec or regenerated record earns a new slot. FORESTS7.json specifies the independent input families and discriminator.

The old Native validator is not layout_for_options. The actual call is validate_model_resource_limits -> preflight_current_field at document29730. Keep its old typed resource checks in their actual order, including main document, note paragraphs, comments and glossary. Already typed old root validation remains before acquisition. At the exact old seam before its first semantic Field preflight, acquire the whole genuine Native forest only if no parent was supplied. Do not run the semantic preflight as an unaccounted old prefix.

Move the existing substantive validator body to this private shape:

```rust
fn validate_model_resource_limits_in(
    &self, parent: Option<&ParseCaptureWork<'_>>, scope: NativeBodyInputScope,
) -> Result<Option<ParseCaptureWork<'static>>>;
```

Continuing field/evaluation/REF/TOC/layout roots select FieldStories, save/staged package/element edit roots select Staging, and the real template2710 root selects Template. The existing independent validator oracle selects Staging with its actual current typed input and current staged-word part set. None means this is a true independent Native entry: after those reached old resource guards create its owner, invoke every preflight with Some(&owner), and return that owned state after successful semantic validation. Some means inherited: run the same old guards, use that exact parent and return None. No child acquisition/finalization. An actual escaping Result returns immediately, never replaced by a Body success finalizer. The existing no-argument method remains only the compatibility independent validation facade and test oracle. It runs the substantive body and finishes returned ownership before Ok. Production continuing into staging/render/edit MUST call the in body and retain ownership through its actual output/install, never call the compatibility facade then start another owner.

The actual continuing callers are frozen in CALLERS7.json. They include to_bytes_as31969, save32744, debug saves_as reference32794, staged_current_output32977, to_encrypted_bytes33066, replace_paragraph/run/table/cell/section41197/41239/41296/41363/41435, staged_output_package48723, updated_main_field_source4592 and template render2710. Their public signatures stay. Each substantive continuing body receives/inherits one work through existing nested methods or creates it at that validation seam. Redundant public save -> staged output validations remain at their old positions but inner calls use Some. Candidate clones and source checks give no new forest. Every old early false/no-op/None/Ok branch checks the retained account before actual acceptance. Two independent inputs of saves_as have separate actual entry forests in the same left-before-right order, not one document funding the other. Its debug reference path remains separately identified compatibility checking, never an implementation accounting bypass.

The actual lower preflight and prepared_current_field bodies retain their proposal6 Result shapes and original raw-equality bypass, nested/current cache order, old KeepStored catch and later old escaping Result priority. Production supplies the true parent. The correct actual layout path is layout_for_options -> cached normal/deterministic or build_layout_input -> engine, with no fictional preflight call at32689.

## Template boundary before the Scoped constructor

There is real selected semantic validation before Native template2710 constructs its Scoped operation at2755. Do not silently renew after it. This needs an explicitly material numeric-parent accepting constructor seam, not a hidden attachment/reset operation.

Add the following opaque concrete argument grouping and one public overload of the existing template-input constructor in existing lower document.rs:

```rust
pub struct TemplateBodyInput<'a> {
    pub data: &'a serde_json::Value,
    pub work: ParseCaptureWork<'static>,
}
impl<'a> ScopedWordOperation<'a> {
    pub fn with_template_word_inputs_with_body_work(
        original_parts: Vec<(&'a str, &'a [u8])>,
        current_paragraphs: Vec<&'a CT_P>,
        current_bodies: Vec<&'a CT_Body>,
        current_texts: Vec<&'a CT_Text>,
        current_fields: Vec<&'a Field>,
        current_word_sources: Vec<&'a [u8]>,
        template: TemplateBodyInput<'a>,
    ) -> Result<Self>;
}
```

This is a proposed API addition for approval, not a currently available constructor or a new Source-producing primitive. The overload moves the EXISTING constructor's substantive body into its common internal implementation. It executes every old input admission/membership/current-field/model freeze/registration/check in the same order and supplies no broader input eligibility. Existing public constructor signatures remain independent adapters with their original selected independent Scoped seed. No arbitrary callback/generic/dyn abstraction is introduced. The grouping avoids an eighth operand and has no builder.

Only an independent Owned MODEL work may be consumed by this overload. The validator's acquisition borrows have ended. Move its actual Mutex<State>, never copy its counters or reacquire its forest, into the operation's already selected WordOperationIdentity allocation before any selected constructor capture. The old registry and Field/template Weak receipts bind this actual operation identity under unchanged Source rules. Scope initialization/registration cannot overwrite or extend this INHERITED MODEL Body limit, baseline, spent, refusal or poison. Its ordinary Source/Original/old work accounting still performs its original prospective commits independently. An actual independent Scoped root continues its previously selected Body union commit rule. Keep this distinction in the private operation's concrete Body seed disposition, `IndependentScoped` versus `InheritedModel`, not in Source/map authority or a caller-supplied public numeric flag. No old quota changes.

A Borrowed or already Scoped work cannot be moved as a new independent template owner. The overload rejects that new contradictory private use with the Body state-unavailable cause before publishing an operation. Inherited template work inside an already live Scoped operation keeps that existing operation and exporter, never calls this new overload. It is not an attach/reset method and cannot replace the Body state of an established operation.

Native render uses the validator's returned Owned state in TemplateBodyInput. On successful constructor, take one existing body_capture_work exporter view, retain it through actual replay/splice/preparation/package commit and final return. The same Mutex has moved once into the existing identity. Namespace spent/refusal never resets. On constructor old Err, return that reached Err and publish no operation. This consumes no borrowed model and adds no account backing Arc separate from the existing operation identity. Existing zero/gap/copy/registration/source rules and generated association are unchanged. This additional constructor surface is a material choice requiring independent assessment and Root adoption.

## Public numeric reader/writer seams needed by Native

The seven Field methods cannot pass a private WordParseContext through a Native call to lower public from_xml/to_xml. Add only the substantive concrete contextual endpoints in API7.json. They move the existing reader/writer bodies into a shared internal parent-taking core and preserve old public independent adapters. Native active paths use them on the same actual bytes, Reader state or Writer, not a serialization roundtrip. They receive mandatory work, grant no Source/map/origin and never initialize/finalize a root themselves.

The reader endpoints are from_xml_with_body_work on CT_Document, CT_Comments, CT_Footnotes, CT_HdrFtr and CT_GlossaryDocument. CT_P additionally has from_xml_fragment_with_body_work, from_xml_fragment_checked_with_body_work and from_xml_after_start_with_body_work for the ACTUAL `quick_xml::Reader<&[u8]>` used by parse_dynamic_toc_field11979. The latter preserves the same already consumed Start and reader cursor, not a new first-root search. It does not invent the source-root declarations that the old Reader lacked. The two fragment forms preserve their distinct current checks. Mandatory parse context forwards Some(work) into all nested lower readers while cursor/map/provenance remain independently Some/None. Generated internal reopen uses these endpoints and the actual parent, never true public open admission as a new Body root.

The contextual writers are to_xml_with_body_work on CT_Document, CT_Comments and CT_GlossaryDocument, to_xml_footnotes_with_body_work/to_xml_endnotes_with_body_work, to_xml_header_with_body_work/to_xml_footer_with_body_work, and CT_P::to_xml_with_body_work<W:Write>(writer,work). CT_P's generic Writer is the existing one with actual Vec and tracked Word output consumers, not speculative generic extensibility. It preserves actual maps/emission/capture of its existing substantive core. Vec-returning methods retain their existing output allocation. They do not append a new copy to emulate a borrowed writer. No context method uses Source role to fix a Publication problem. Existing old independent adapters own/finalize as selected previously.

Native active build_layout_input, layout_story_body, physical legacy story paragraphs, REF/TOC/generated story parsing, current source writes, staging/reopen and template paragraph replay call these exact endpoints wherever their actual selected root is already available. CALLERS7 records their source sites. Scalar settings/numbering/style serialization that cannot reach the selected Body mechanism retains its own old policy, no fictitious new parent credit. Current old byte/source/map scopes remain separate operands. If an actual typed writer requires an existing mapped emission, do not substitute a no-map contextual Vec path. Use its existing mapped core and same account.

## Layout contexts and true roots

Keep public LayoutInput storage unchanged. It has no persistent work handle and no lifetime parameter. No Engine field stores an operation account between calls. Add a crate-private concrete `LayoutReadContext<'a> { pub(crate) input: &'a LayoutInput, pub(crate) work: &'a ParseCaptureWork<'a> }` in existing engine.rs. It groups real immutable model selection with the required account. Its type and two fields are pub(crate) because actual table.rs and lib.rs consumers must name/reborrow them. It is never public API. It has no forwarding methods, Deref, factory inference or separate algorithm. Existing substantive internal methods receive this context in PLACE of their input parameter where that call subtree reaches selected work. Pure layout-only leaves may borrow context.input as today. No extra argument is added to the existing long paragraph/table signatures.

A prepared Cow<LayoutInput> is a derived view, not another acquisition. Construct a short reborrowed context against that exact prepared view and the SAME work after its mutation. Do not retain an immutable context borrow across Cow::to_mut. Split immutable scope before mutation, then reborrow. Actual table/header/footer/textbox adapters carry the same work even where they select another current view or no SourceRegistry.

Add a second private concrete `CachedFieldReadContext<'a> { view: RevisionView, input: Option<&'a LayoutInput>, work: &'a ParseCaptureWork<'a> }`. The existing seven-input stored_note_cache_runs becomes six inputs: field, inherited properties, source, inherited_locked, cached_child and this context, replacing view plus optional input. Recursive cached children use this same context. append_cached_note_contents/content_note_references/paragraph_note_references replace their old view parameter with this concrete context. body_note_references and note_labels receive the LayoutReadContext. A missing LayoutInput or source never erases work. This closes the actual None-input note path at4435 as well as the placed path13073.

SourceRegistry::for_input/for_body receive the actual context. collect_story_body/table/cell/control/register_fields/register_text_boxes and their nested remember helper receive the same work while retaining actual node/story/path/old preparation_error behavior. At764 use source_replacement_with_body_work, preserving its old Ok(Some) catch rather than assigning all ignored old Err to preparation_error. A new swallowed Body refusal stays sticky. stored_note_cache_runs4241 uses contextual owner projection. Ordinary preparation12999/13013 uses contextual validate/normalize. All actual note/ref/navigation/sequence/shape registries, including late textbox for_body15819, remain in this account. Equal input or cached source stamps supply no new root.

Actual prepared_semantic_layout_input and prepare_layout_body/paragraph/run/control/table/row/cell_projection also forward work to revisions. Add the public substantive `CT_Revision::physical_content_paragraph_mut_with_body_work(&mut self, work: &ParseCaptureWork<'_>) -> Result<Option<&mut CT_P>>` in existing revision.rs. It uses the already proposed private physical materializer with this mandatory parent and the old optional cursor/scoped flags independently. Same parent through actual semantic recursion, including drawing shape.text and shape.text_body. Legacy nonfallible accepted-view getters retain their separately selected narrow policy and are not claimed as accounted readers.

At true standalone layout/sequence/measurement and public detached-table entries, preserve already reached old resource/view/width/font guards, acquire from the actual original LayoutInput/detached operands with for_layout before the first selected closure, and hold that state through the entire returned result/cache acceptance. Helpers called under a parent acquire/finalize nowhere. API7 lists the three cross-crate accepting hooks and two navigation setters. Existing standalone public APIs retain signatures and healthy values, but new acquisition/refusal/poison returns the existing Result channel with the selected Body cause mapped at its existing error-type boundary. Ordinary optional catches remain at their actual old locations. Never classify a message to distinguish new failure.

The new public hooks are layout_document_with_reusable_engine_with_body_work(engine,input,work), engine::evaluate_sequence_fields_with_body_work(input,work), measure_content_deterministic_with_body_work(input,content,width,scope,work), and WordSequenceSnapshot setters with_body_work. The setters include exclusions and failure. They preserve old duplicate/path/stamp validation and finish the channel before assigning navigation_document/part/failure/exclusions/owners. The old failure setter's call into exclusions uses the same inherited parent. There is no fresh root for attaching a fallback diagnostic.

## Native layout, cache and sequence acceptors

Native layout_for_options/cached_layout/cached_deterministic_layout and caller-font/bundled paths become substantive internal parent-taking bodies with their public independent adapters unchanged. Acquiring Native input happens BEFORE build_layout_input's first selected part parse, not after a derived LayoutInput exists. A genuinely inherited field/update/TOC/generated-table caller passes its actual work. Standalone layout acquires its original Document forest once. The old accepted-view cache hit/currentness test remains where it is. A cache hit under a supplied refused/poisoned account cannot publish success: check at that actual return. Do not infer account identity from a cached result or cache key.

build_layout_input/build_layout_input_with_fonts/layout_story_body/navigation_exclusions_for_input receive the same parent. Header/footer/note original OPC reads and generated document wrappers use the contextual reader seams. The actual navigation catch58770 retains its Err-to-navigation-failure conversion, using set_navigation_failure_with_body_work on that same owner. Its final otherwise-successful LayoutInput acceptance checks work. Parent state is not a navigation failure string.

All eight current Native reusable-engine calls32579/32644/32713/32721/57516/57556/57598/57706 use the new hook. All six production sequence calls in field3089/3205/12793/16341/37934/38663 use evaluate_sequence_fields_with_body_work. Their enclosing navigation/evaluate/discover/deterministic-TOC/authority/generated-source helpers receive the existing current root. Field page_field_updates, text_box_page_field_updates, Evaluator layout reads, both staging passes of rebuild_generated_tables and actual save-with-updates retain the same parent. The true Native measure_content root acquires before its source-wrapper parse and passes its original root through derived block selection and the contextual measurement hook. Its literal positive-width/source-owner/currentness checks remain ordered as before.

Engine's existing layout transaction already stages pending paragraph/table/header-footer caches. Preserve actual old layout/ref projection/note convergence Results before final cache publication. After pending queues are detached and old cleanup runs at5170, turn only an otherwise-Ok result into the mapped Body Err before the `if result.is_ok()` publishing block5181. Pending queues are dropped on refusal. Do not publish their entries, media registry, retained source snapshots or success result. An actual old Err remains unchanged and the existing error cleanup still runs. The note-sensitive retain predicate inside that success block can itself perform selected note projection: run its actual checked predicate work while retaining the old catch behavior BEFORE the final successful publication gate, retaining the same keep/drop decisions for healthy input. No new parent or flag is obtained from the cache key paragraph. Charge those real calls, and a swallowed refusal blocks the block's final installation.

layout_with_provenance checks after actual old successful inner result before assigning last_field_source_xml/last_text_box_owner_indices and returning nodes. measure_content checks its same owner before its existing result.is_ok media-stage publication. Reusable Engine restoration/error clearing remains as currently implemented. Native layout cache assignment/cache-return and actual package/model/output installation check their parent after reached old success. Already completed unrelated font/cache/old callback side effects are not declared globally rolled back. No blanket no-later-allocation promise is made.

## HTML and Markdown, root through actual output

Preparation is no longer an independent production root. The genuine independent root is each outer public conversion on its actual HtmlInput. Acquire for_document(input.document,None,None,None,[]) before selected preparation, and retain this account through the entire HTML or Markdown String acceptance. HtmlInput's styles/numbering/media/scalars provide no new Body credit. Existing aliases to_html_document/fragment and with_charts invoke substantive internal bodies on this same work rather than creating another root. No input type field or public rendering signature changes.

The selected new compatibility frontier for these nonfallible String surfaces is whole empty String on genuine acquisition failure or otherwise-successful final Body refusal/poison. No partial markup prefix, empty-body document scaffold or scalar fallback may claim successful rendering after that state. Legitimate empty output remains indistinguishable. This material outcome must be documented in HLD10 and actual method docs, and tested independently for document/fragment/Markdown. Ordinary old preparation/projection errors still follow their old scalar/bool/Option fallbacks when Body is healthy. No arbitrary old Err is classified as a new Body failure.

prepare_field_display_in(field,work) is the existing substantive optional preparation body. It neither creates nor finishes an account. Its returned owned Field is a derived candidate and never seeds another root. The existing no-account-signature private prepare_field_display remains only the genuine independent test/internal compatibility entry: acquire original Field, invoke the substantive body, finish before Some. All shipping calls use in and an actual conversion work. The current effective-display/path/depth checks, one clone, child order, refresh then normalization and healthy value checks stay unchanged.

Extend the existing private FieldContext with optional work reference beside prepared/properties/enclosing_link. The only None callers are actual scalar/nonfield output contexts that cannot reach prepared Field processing. On a shipping Field branch work is mandatory from its enclosing conversion. Missing work at such a new contradictory private call fails local prepared selection without constructing a default owner and cannot provide conversion acceptance. emit_prepared_field uses cached_result_owner_projection_with_body_work. Its prepared=true recursive children pass the SAME context/work to emit_run, including hyperlinks and local property overlays. The actual optional error-to-false behavior remains. Its local emitted string and root output are not returned as a successful prefix after refusal. The outer root finalizer discards all staged output.

Markdown's emit_markdown/emit_paragraph/emit_table/collect_cell_text/collect_paragraph_text/collect_paragraph_segments/collect_run_segments/collect_field_segments/collect_run_pieces receive the same immutable work through their existing substantive recursion. Group it with the existing inherited marks/following field context instead of adding an eighth argument. The grouped concrete private `MarkdownFieldContext<'a>` contains actual work, inherited marks, following text and prepared state. It is a data context, not a parallel formatter or callback engine. Existing literal whitespace/link/special/mark/layout decisions stay where they are. collect_field_segments1176 uses the contextual projection and passes work through recursive prepared paragraph/table content. The selected original and prepared Field are kept separate, with fallback content still from the actual original operand. Neither preparation nor accepted owner CT_P is a capacity source.

Existing pure scalar/raw accepted-view getter policies remain their explicit legacy routes, not scoped evidence or permission to drop an available account at a selected Result call. Actual body/paragraph/control/table traversal keeps all source and formatting semantics. The outer public conversion finalizer returns whole empty only for its separate Body state, regardless of which old Option catch swallowed its new refusal. Two truly independent public calls each acquire their own actual original HtmlInput forest. A public caller-supplied unrelated prepared copy is a new actual held input, but recursive private reuse inside one conversion is not.

## Error, ownership and work closure

The common ownership law starts with immutable input during fallible acquisition, then drops those borrows and retains one Owned work or existing Scoped identity. Every derived model/writer/parser gets a synchronous borrow. Preserve actual old Result and gate real success/install before dropping the owner after its root. No returned Field/model/sequence/layout value borrows the account. Contexts reborrow into local overlays only. Lock is never held over recursion, output, parser, callbacks or mutable operation use.

For Result roots return actual Err without replacing it by finish. For otherwise-Ok roots finish then accept. At optional/internal caught parse/projection Err, preserve the old fallback and let the same sticky Body state decide next selected output/true success. Unit refresh still gates coupled assignment only on Some. Standalone None still finalizes, inherited None is local Ok. Private earlier scalar/child changes and update-then-save intermediate commit remain honest partial effects. Scoped/exported retry remains same state. Fresh genuine root acquires independently. No Source/map receipt is satisfied by Body finish.

Measure actual new borrowed-array metadata, owner/slot visits, context reborrows/retained copied fields, raw/context bytes and real output invoices. No per-child full acquisition, new whole-document clone, semantic projection for capacity or extra input XML census is permitted. Public contextual readers do not rescan to manufacture input admission. Their old specialized local checks remain, while their Body root is inherited. Public contextual writers retain actual source/map/emission operands and preallocation admissions. Test observers go at real factory/move/loop/debit/finalizer/copy/install sites, never fixed failure-derived constants.

## Material interface and scope decision

API7.json is the exact proposed public addition/change inventory. for_document is an amendment to an unimplemented proposed API, not a shipped signature change. for_layout, the numeric template-parent overload/grouping, concrete contextual readers/writers, one Revision materializer, three layout/sequence/measurement hooks and two navigation setters and rendering whole-empty frontier are material choices requiring different full assessment and Root adoption. There is no new Source/map/role constructor, numeric setter, trait, feature, file/module, LayoutInput field/lifetime or persistent Engine account. The template overload reuses actual existing Source admission rather than creating a bypass.

New EXISTING consumer files beyond6 are rdocx-layout/src/lib.rs and engine.rs, plus rdocx-html/src/lib.rs and markdown.rs. Existing rdocx-layout/src/table.rs now has actual product context forwarding beyond its old literal-only migration, explicitly part of this material scope. input.rs is read-only applicability and its public LayoutInput remains unchanged. Existing Native document/field/template and all previous lower/test/HLD migrations remain. Existing fifteen lower files suffice for the added endpoints. Math remains storage-only. Future compile/source review may reveal another current callable, which must be reconciled as an actual design delta before approval, not silently called covered.

Update HLD03 ownership, HLD04 capture/publication/namespace/Source separation, HLD10 actual API and whole-empty/no-update frontiers, HLD12 evidence/changed consumer checks and HLD14 current component scope before implementation verification. Rust public API docs, SemVer/F321, installed/package/WASM/binding compile applicability include every material surface. No new Python argument/method is selected. Actual behavior changes retain intentional hash49 delta review and deterministic-font rules, no worker baseline rerecord.

## Literal controls and authority remaining

LITERALS7.json and CREATOR-ACCEPTORS7.md specify independently fixed creator/input/consumer/frontier controls. Extend the existing21 F405 selectors, preserving exact command file and four configurations. Changed HTML/layout crates additionally require their already existing affected tests and scoped check/strict Clippy carriers under a separate future grant. No test is currently compiled or run. New controls use actual parser-created ordered fixtures, real current glossary/raw/context/Math storage and current Native paths, not private invented ordered state or Source.

Retain record50/38/36, namespace27/25/52 versus old output44/69, original T2/T3/T8/T9/A10, Q1325 uniform current None and Q1326 maps/foreign/consumed receipt exactly. Retain all A1-A12/T1-T12/current LOCAL, every original F352 A1-A9 and future F339 A6 composed LOCAL, F338 checked textbox A3 and F362 actual integrated provider plus terminal. No provider is completed by this proposal. Existing installed/native/Word/schema/hash49/resource/RSS/SemVer/full debt and actual OLD/FIXED/sensitivity/restoration/source/scoped/HLD/full-microscope/integration gates remain pending.

Different full pass4 must assess this complete effective contract, including new public surfaces and any rejection frontier, before Root approval. No self-approval, execution grant, implementation lease, canonical/status change or runtime credit. END proposal7.


# F405 owned closure7

NONAUTHORITATIVE complete transport table. All new operands are proposed. This table supersedes OWNED-CLOSURE6. Source lines bind SOURCE-BINDINGS7.json. CALLERS7.json is the complete lexical discovery inventory including tests, while the production routes below and proposal7 are controlling.

| Existing source/call chain | Concrete proposed account flow and acceptance |
|---|---|
| lower text8068 unit refresh ->8075 nested projection ->8077 paragraph text | Public held-Field factory once. New substantive Result body receives &work. Some check before coupled assignment. None local Ok. Public final check |
| lower text8407 pair getter ->8416 triple getter ->8455 nested projection | One whole-Field root owned by triple facade. New private/contextual triple body receives &work. Pair maps returned triples, creates no root |
| triple recursion8427/8472/8497 | Same &work into contextual selector. All borrowed output lifetimes belong to self. No child public facade |
| effective selection8713/nested_effective_segments8785 | Retain source-proved stored-only ordered early Some. Do not claim this proves direct selector or refresh |
| lower text24955 and26394 cache/source tests | Actual enclosing contextual writer/source account goes to nested_cached_projection_in. No factory from serialized paragraph or synthetic run |
| lower text15573 parse_complex_field ->cached_display_segments | Replace public getter use with contextual triple body and existing pair mapping under actual WordParseContext.capture. Same initial XML/parent owner |
| lower nested projection ->field_result_paragraph_text ->append accepted/current run ->run_wrapper_paragraph_in | Forward Some(actual work) into old optional wrapper parse. Retain caught ordinary Err/None and sticky Body channel separately |
| lower public Field validate/source replacement/projection/normalizer/setter | Existing independent creator/finish plus contextual substantive body. Absent owner/no-op old checks retain order. Inherited bodies acquire/finalize nowhere |
| Native field18083 preflight_current_field | `(field, parent: Option<&ParseCaptureWork>) -> Result<bool>`. Actual production Some. Standalone test/internal None owns whole Field. Contextual validate then contextual source_replacement in the same actual Err/raw-equality branch |
| Native field18099 prepared_current_field ->nested normalize | `(field, parent: Option<&ParseCaptureWork>) -> Result<Field>`. Production Some. Preserve preflight-before-clone. Same parent through argument/switch/cache children and contextual normalization. Standalone original Field factory only for real independent None |
| Native field18130 collect_ref_cached_note_references ->18159 preparation | Add `work: &ParseCaptureWork` to collector and nested collect. Preparation Some(work), then contextual owner projection for every reached Field. Used4346 and20121 |
| Native field19008 ref_comment_replacement_ids ->19019 synthetic one-Field run ->19308 append | Add mandatory work to both functions. Temporary cloned Field/run gives no new acquisition or bytes |
| Native field19308 append_ref_cached_run ->19320 preparation/19323 owner projection/19358 direct cached view | Fifth operand work. Existing already_prepared branch unchanged. Use contextual projection and triple-to-pair mapping, not independently rooted public cached getter. Recursion19338 retains same work |
| Native field19392 append_ref_target_paragraph ->19405 append | Fifth operand work. Retain start/end positions and actual accepted-run selection |
| Native field19494 ref_bookmark_runs ->19535/19607 target paragraphs | Third operand work. Existing main/related story selection/error/result unchanged. No owner from parsed temporary paragraph |
| Native field19636 Evaluator ->20065 prepared-current ->20121 note references | Evaluator<'doc,'work> stores actual `&'work ParseCaptureWork<'work>`. new/for_mail_merge gain final work borrow. Keep KeepStored fallback and message, true outer Result finalizer checks sticky state |
| Evaluator19764 refresh_main_bookmark_sequence_text ->19817 update projection | Use self.body_work. Temporary projection cloning provides0 bytes. Candidate/private partial effects retain their old scope |
| Native field22701/22730/22743 apply paragraph/run/Field | Four-input helper bodies with final mandatory work. Propagate same parent through all child calls, setter22776, refresh22786 and normalize22788. Preserve old index and assignment order |
| Native field3603 text_box_page_field_updates ->3685 paragraph updates | Existing helper gains final work borrow. Physical source paragraph parser/writer/replacements forward it. Input is held current source, generated patch is not a root |
| Native field4437 apply_cached_physical_field_updates ->4474 textbox update | Existing method final work borrow, then contextual apply_cached_field_updates and patch publication check |
| Native field4506 apply_cached_field_updates ->4532 related update | Final work borrow. Keep XML-character prefix, updated==0 branch, source inventory and invalidated-signature errors. Gate actual part/model install after reached old successful work. No private whole rollback fiction |
| Native field updated_main_field_source ->4714 paragraph update | Final work borrow. Main source capture/write/reparse keep actual original context and same account. Generated output gives0 capacity |
| Native field3193 evaluate_fields_with_policy ->Evaluator3199/3202 | Final work borrow. Public evaluate_fields owns entry forest once before first selected preparation, returns actual old escaping Err or otherwise finalizes before evaluations |
| Native field4182 update_fields_with_policy ->4189 evaluation ->4417 candidate setter ->4427 physical updates | Final work borrow. All helpers use it. Candidate setter uses contextual method. Existing count/note/comment source/copy errors and publication order remain |
| Native public3418 update_fields | Acquire on genuine input before first selected phase. Candidate flush/preparation/body uses work. Existing prepare_and_reopen_staged internal contextual path uses same work. Check before commit |
| Native public3430 update_all_fields | One owner, contextual evaluation/ordinary/layout methods. Their public facades are NOT called inside this path. No renewal in inner staged clones/reopen |
| Native public3483 layout fields and3473 page mapping | Public layout owns input once. Existing substantive update-layout body takes work for update_all reuse. Page count maps existing report without a second owner |
| Native field3721 rebuild_toc ->3755 parse_dynamic_toc_fields11904 ->Evaluator11919 | Rebuild root work forwarded through TOC helper, current paragraph preparation and generated XML parsing. Raw TOC input belongs to already held part root. No root from synthesized wrapper |
| Native field12782 discover_toc_sources ->Evaluator12832 | Existing helper gains final work. All actual rebuild callers forward their root. Keep numbering/bookmark/sequence checks |
| Native field5273 mail_merge ->5293 update_fields_with_policy | Per independent record output owns actual input forest, passes same work through update and existing prepare/reopen, checks before push. Composed sections/rich path inherits its selected outer/scoped input account, no re-entry to independent facades |
| Native document32816 prepare_current_field_models ->32850 preflight/32866 and32869 preparation | Final work borrow beside actual template tuple. Real template caller exports same operation identity once before mutable operation use. Plain staging owns actual Native root. All fallback branches Some(work) |
| Native document33162 prepare_staged_package_in ->33171 current fields | Existing staging context carries mandatory parent through field preparation, lower part writers and internal reopen. Native true public open retains its original initial XML admission. Internal generated reopen does not reseed |
| Native document29705 validator and actual layout_for_options32685 | Actual validator creator before semantic preflight, retained through Native continuation. Layout follows cached normal/deterministic or build_layout_input, no nonexistent preflight edge. New layout/sequence hooks inherit mandatory work |
| HTML emitter19 preparation and emitter532/Markdown1176 actual projection | One outer conversion owns original HtmlInput.document. Private preparation and recursive prepared projection inherit through final whole output acceptance. No root from prepared Field |
| Native field38028 rebuild_generated_tables ->38041 generated_table_owners ->38233 cached display | One genuine document root before prepare_staged_package. Add fifth work operand to generated_table_owners and pass into parse_dynamic_toc_field. Use contextual triple selector plus unchanged pair/Hyperlink predicate. Preserve early owners-empty Ok(report), collation diagnostics and final commit gating |
| Native field5437 save_with_field_updates /5447 to_bytes_with_field_updates | One work through contextual update and actual save/bytes driver. Preserve current update commit BEFORE save, so later old save Err does not falsely roll back earlier update. Gate each actual acceptance with the same sticky owner |
| Native run319 cached-display pair adapter | Existing mapping only. Lower facade owns exactly once. No account member in Run, no lifetime/handle invalidation change |
| Layout engine41112 and Native/lower test-only direct methods | Genuine standalone compatibility controls, not production parent edges. Do not fabricate a parent to hide account acquisition |
| Native continuing validation sites | document31969/32744/32794/32977/33066/41197/41239/41296/41363/41435/48723, field4592 and template2710 retain the returned owner or supply their actual parent. Standalone compatibility validator finishes only when it truly ends validation |
| Native template2755 existing constructor | New seven-input numeric-parent overload consumes Owned MODEL state after semantic validation, moves same Mutex into existing operation identity, retains unchanged capacity/spent/refusal and old Source admission. Existing independent constructor unchanged |
| Native current glossary32955 to staged preparation33171 | for_document includes actual typed glossary before validation/mutation, plus each true selected held raw slot. No per-glossary/Field renewal |
| Native reusable-engine calls32579/32644/32713/32721/57516/57556/57598/57706 | All use contextual reusable-engine hook with actual parent. Derived LayoutInput/Cow/reusable Engine supplies0 new capacity |
| Native sequence calls field3089/3205/12793/16341/37934/38663 | All use contextual sequence hook. Navigation exclusions/failure setters and their SourceRegistry validation inherit the same work |
| Native build_layout_input58260 and catch58770 | Same work before selected part parse. Contextual readers, navigation old catch and same-parent failure setter. Check before otherwise successful input acceptance |
| Layout SourceRegistry for_input449/for_body247 and remember764 | Contextual source replacement, actual scoped story/path/node collection and old optional catch. No account from SourceRegistry/Field/None source |
| Layout stored_note_cache_runs4197 and old None-input call4435 | CachedFieldReadContext mandatory work independent of optional LayoutInput. Contextual owner projection4241 and actual placed call13073 share it |
| Layout projected ordinary Field12999/13013 | Mandatory contextual attachment validation and normalization before actual stored-cache production. Old LayoutError mapping retained |
| Layout prepared_semantic_layout_input14892 and seven typed prepare helpers15063 to15220 | Contextual Revision physical materializer, same work through drawing/control/table/row/cell/body and prepared Cow view. No public independent revision adapter |
| Layout transaction5170/5181/5216 | Preserve old Results/cleanup and note-retain predicate work, then check Body before staged cache/media publication. Source snapshots4908 and measurement4826 also gated |
| Layout lib standalone entry facades610/615/652/688/723/737/749 plus Engine/layout_paragraph and public table::layout_table410 | Public signatures unchanged. for_layout now accepts actual detached CT_Tbl as its seventh operand, with one whole input+table acquisition and final otherwise-successful TableBlock gate. Inherited Engine measurement4876 uses existing layout_table_with_provenance and same context instead of re-entering public table |
| HTML public document/fragment/Markdown aliases88 to134 | Same root into substantive converter. Finish before whole String acceptance. New dedicated failure produces whole empty, not partial output/scaffold |
| HTML recursive emit_run/emit_prepared_field and Markdown collect recursion | Existing context carries mandatory work for Field paths. Actual projection uses contextual method. Old ordinary catches/fallback retained, Body finalizer forbids refused prefix |
| Native lower contextual part/P reader-writer endpoints | Generated source/staging/reopen, dynamic TOC already-consumed Reader, template P replay and current source serialization forward numeric parent alongside actual old map/source/emission. No new root/input enrollment |

## Concrete private body shapes retained

Evaluator remains `Evaluator<'doc,'work>` with `&'work ParseCaptureWork<'work>`, independent of its immutable document/context lifetime. Constructors new/for_mail_merge receive the actual operation borrow. apply_updates_to_paragraph/run/Field retain their four-input bodies with final work. append_ref_cached_run and append_ref_target_paragraph retain their existing five-input signatures from6. RefBookmarkCache owns no account.

The Native validator returns optional owned state independently of its ordinary result so a continuing successful operation cannot discard the account. Native continuing methods use existing substantive `_in` bodies and explicit mandatory work. Existing public independent adapters create/finalize once. Scope fallback, map/cursor/source absence, candidate clone and no-plan result cannot create/erase a parent. Template consumes an owned root only at the specified numeric-parent constructor overload, moving its actual Mutex into existing identity without renewal.

All private contexts reborrow synchronously. No returned model/reference borrows account. LayoutReadContext replaces an input argument rather than adding another long-arity parameter. CachedFieldReadContext replaces view plus optional input. MarkdownFieldContext groups existing marks/following/prepared state with actual work. HTML FieldContext adds work, with no new formatter algorithm or wrapper that forwards methods.

Affected lower contextual readers/writers remain actual substantive old bodies. Normal whole-Field public facades retain healthy and new compatibility semantics. Actual old Result/catches and partial effects remain. No Source/map proof follows from numeric work.

END owned closure7.


## Q1354 detached Table continuation

The exact public nine-argument Table entry, same-owner factory/acceptor, existing provenance/nested/intrinsic call census, old Result/side-effect policy and actual independent Table storage/ordered-Field controls are Q1354-PROPOSAL8 and TABLE-LITERALS8. No other proposal7 transport row changes. All inherited table paths remain on their current parent, including trials with sources=None. END owned closure8.


# F405 Q1354 D6 bounded proposal8

NONAUTHORITATIVE normal authoring after complete full pass4. This author wrote proposal7 and cannot independently review this amendment. Full pass4 reports1D0S0N and closes prior D3/D4/D5 at contract level. Only the detached Table factory/creator/acceptor gap is revised. Different affected pass5 and Root adoption must precede application. No product code or runtime is changed.

## Actual current entry and selected minimum

Existing public table::layout_table at table.rs410 accepts a genuine `&CT_Tbl` independently of `&LayoutInput`. Its public module is exported at lib.rs13. Existing layout_with_styles2412 creates an empty input.document.body and passes its separately borrowed table at2459. The nested-table test has another real empty-input call2733. The input need not contain that table. This is a supported actual operand shape, not invalid geometry or a reason to use another document's capacity.

The table path calls the existing substantive layout_table_inner471, which makes its existing resolved_table clone498 and descends cells into engine::layout_paragraph_with_source_in_table1739. The selected ordinary Field path validates/normalizes12999/13013 and then projects actual stored fields. Autofit intrinsic measurement1511 may reach the same cell at multiple trial widths before final layout755. All reached selected outputs remain paid, even with source=None. Nested table/control paths1776/1913 call the same substantive inner function. None of these is a new root.

## Concrete factory amendment

Append one actual detached-table operand to the UNIMPLEMENTED proposed public for_layout factory. Its seven inputs become:

```rust
pub fn for_layout(
    document: &CT_Document,
    notes: [Option<&CT_Footnotes>; 2],
    headers_footers: &[&CT_HdrFtr],
    story_bodies: &[&CT_Body],
    detached_paragraph: Option<&CT_P>,
    detached_content: Option<&BodyContent>,
    detached_table: Option<&CT_Tbl>,
) -> Result<ParseCaptureWork<'static>>;
```

This is an amendment to proposal7's six-input factory, not a shipped signature change or an additional factory/overload. API8 records the exact difference. Every already selected standalone whole-layout/sequence/navigation primitive supplies None in this seventh position. Standalone layout_paragraph supplies its actual detached Paragraph and table=None. Standalone measurement supplies its actual detached BodyContent and table=None, because it already owns that actual content. The public detached table creator supplies paragraph=None, content=None, table=Some(tbl). Never build a BodyContent wrapper or clone a table for acquisition.

Inside lower document.rs, enqueue `HeldModelInput::WordOwner(WordOwner::Table(tbl))` from the actual optional borrow on the SAME acquisition frontier/owner/slot ledgers as the other factory inputs. WordOwner::Table is already the concrete actual enum variant at document1548. No new HeldModelNode variant, type/module, trait, generic, Source role or XML parser is needed. The substantive current Table/Row/Cell/property/control/Field/private-source/raw/context/Math successors remain those already selected in proposal7's fifteen lower files.

Deduplicate by the same concrete owner-kind/address key and actual member/index storage slots. If tbl is the exact Table borrowed from one input.document/body/story BodyContent, its earlier reached Table owner key and this explicit operand are identical and count once. A reference to that actual Table and a reference to its enclosing real BodyContent do not create two Table owners. Actual repeated shared FieldSource/paragraph/normalized blob allocations also count once. An equal separate CT_Tbl is not the same owner, and its owned raw/context slots count separately, while genuinely shared Arc allocations still deduplicate. No pointer/text/byte match grants Source authority. Active cycles retain the selected new acquisition error. All scheduling/dedup metadata remains fallible.

## Public signature and exact creator/acceptor

Keep the existing nine-argument public layout_table signature byte-for-byte: tbl, available_width, styles, input, media, mutable FontManager, mutable NumberingState, mutable diagnostics, optional doc_grid. No extra public table argument, generic or table-work API is added. All existing source callers retain this signature.

At this genuine independent entry, collect actual existing LayoutInput document/note/header/footer/story-body references and the ACTUAL tbl borrow, call amended for_layout once, and drop acquisition frontier and immutable scheduling borrows before the old layout_table_inner body makes its already existing resolved clone. There is no reached old table/body resource prefix before this call today. Do not insert a fictional model validation or arbitrary width error as an old prerequisite. New acquisition is the explicitly selected new frontier before the first selected closure and before that existing clone. It may precede an unvisited old error, as the MODEL policy permits. Existing old internal checks and their relative order remain unchanged.

Construct the existing proposal7 crate-private LayoutReadContext from this actual input and the local owned work. Call the SAME table core, then retain its actual Result. If Err, return that exact reached LayoutError and cause unchanged without success finalization. If Ok((block,semantics)), perform the old public block selection, finish the same Body work at this actual outer TableBlock acceptance, map only its new cause through the already selected LayoutError boundary, then return the owned block. An empty otherwise-successful table also finalizes. Do not return an empty/fake TableBlock, partial successful prefix or alternate plain-cell output on refusal.

The account owns only numeric state. Its 'static result does not borrow tbl/input/styles/media/fonts/numbering/diagnostics. The caller retains its ordinary immutable tbl/input borrows through the synchronous core. No acquisition table reference survives in the returned state. LayoutReadContext reborrows input/work only for this call. TableBlock, TableSemantics, cell blocks and text/paint results remain their current owned values and borrow neither account nor original table. No mutable table API or persistent Engine account is added.

Existing FontManager/NumberingState/diagnostics may have their old partial changes before a reached error. Preserve these side effects honestly. Withholding the final TableBlock is not a new all-state rollback promise. Earlier unrelated font work is not refunded or called Body input. Source registries, physical paint scopes and maps remain separate.

## Inherited callers and concrete context migration

Use the existing substantive table::layout_table_with_provenance and layout_table_inner paths with proposal7 LayoutReadContext replacing their old input parameter. Preserve their existing12/13 operands and all old sources/story/path/doc_grid/top_level values. Existing layout_cell_content, layout_control_cell_content, intrinsic-width and cell-trial functions forward that exact context in place of input. They do not call public standalone layout_table or acquire a new table/paragraph/cell/Field account. No forwarding-only table helper is introduced.

The actual Engine measurement call at4876 currently re-enters public layout_table. Migrate THIS one to existing crate-private layout_table_with_provenance, using the same actual tbl/width/styles/media/font/numbering/diagnostics/doc_grid and inherited context, sources=None, story=WordStory::Document, path=&[]. Select its .0 TableBlock before total_height exactly as the old public adapter did. Its top_level remains true. This avoids a second factory during an already active measurement and adds no public table-work API or new wrapper.

The actual four other engine::table provenance calls7299/7356/15869/16954 keep their current sources, story and physical path, just forward the same actual context. The two local nested-table calls1776/1913 stay in layout_table_inner with top_level=false. Public table.rs tests2459/2733 keep their genuine standalone public calls. CALLERS8 binds this exact census and the two distinct intrinsic/final cell passes755/1511.

Intrinsic autofit trials retain their old cloned local numbering/diagnostic state and their actual number/order of measure calls. Rotated cells take their old single trial and ordinary cells their old minimum/maximum trials. Same work across all trials and final production. Each actually repeated namespace output pays its real invoice, even if a later trial overwrites or discards a local block. No per-trial reserve renewal or logical-final-table-count proxy. A trial that is never reached pays nothing. Old declared nested-grid shortcut still avoids its existing work and does not invent a paid call.

## Old Results, optional catches and finalization

Existing table/paragraph/model/resource/namespace/ref/note errors propagate or remain caught exactly where the current code does so. A real Body refusal may be caught by an existing optional lower projection, remains sticky in this table's SAME owner and prevents the next selected output or final otherwise-successful public TableBlock. An ACTUAL old escaping Result retains priority. The public adapter never overwrites Err with a new finish error or classifies messages. No old Field or normalized-output sink input changes.

Inherited table methods are local producers. They neither acquire nor finish the outer owner merely because they return an internal TableBlock. Existing Engine layout/measurement/cache/media/root acceptance gates remain the proposal7 gates. No unvisited later old error is promised chronological priority over a real new selected-output refusal. No swallowed new refusal is permitted to become a public successful block. Fresh independent calls acquire fresh real input. Inherited/scoped retry never renews the supplied owner.

## Independently fixed controls

TABLE-LITERALS8.json freezes complete actual Table XML and scalar/storage operands. Keep proposal7's parser-produced ordered Field fixture and Body-reentry anchor unchanged. The table literal has fixed grid4680, layout fixed, one actual row/cell and the real ordered Field in its paragraph, plus retained foreign raw/context. Parse through actual CT_Tbl::from_xml_fragment_checked4531, with a real complete namespace root. Assert actual ordered Field/source setup through the existing test-owning boundaries, not private mutation. Empty LayoutInput with sect_pr=None is the exact existing layout_with_styles operand shape. Public healthy layout must complete with correct stored text/order and real nested/control counterparts, preserving old layout geometry/paint observations independently frozen before implementation. Positive finite dimensions are supplementary, never sufficient alone. Use actual FontManager::new_deterministic() as already used by Engine::new_deterministic, so no new baseline relies on system font discovery.

Use a separate concrete new-model storage control to fix arithmetic without parser output as an oracle. Empty genuine input and a new table with one plain scalar paragraph have B0 in this selected raw/context domain. Put the literal22-byte raw `<x:a xmlns:x="urn:k"/>` in the actual table.extra_xml slot and add the real CT_RPr.language_extra_attributes stored pair (`xmlns:x`,`urn:k`) on that plain Run, leaving other raw/context empty. The stored mixed-bag rule contributes12. Independently expect B34 and K124*34=4216. These slots are real held storage, not generated output. Validate ordinary layout separately using the actual namespace-complete positive. The declared namespace bag is not a QName validator or credit for a scalar property. BODY/default fields and retained alternative contexts are initialized explicitly so no hidden record is assumed empty.

For the admitted parsed ordered-Field table, independently enumerate every literal retained raw/context/member/Arc slot using the already selected reference storage classification BEFORE the factory. Add the actual Table/Row/Cell/property slots to that Field/source ledger exactly once. The expected total is the checked sum of those actual literal-owned slots, not a serializer length, a future output/counter or B34 transplanted onto a parsed table. Table-specific slot additions/removals have exact22/12/34 deltas with every other actual stored alternative held unchanged. Preserve old record/source/checker work separately.

The in-forest partner borrows the SAME actual CT_Tbl from its existing BodyContent::Table in the same input, and supplies that borrow as detached_table. Expected total and Table/slot ledger counts equal forest-only acquisition, not double. Its enclosing real BodyContent plus Table path also remains once. An independently equal table partner contributes its separate owned22/12 slots again, but shared ordered FieldSource/paragraph/blob storage stays once. No table is copied merely to obtain the in-forest borrow. Existing old resolved clone is not part of acquisition. The lifetime control acquires in a lexical scope, ends all scheduling borrows, mutates/drops the original afterward and confirms numeric state has no retained borrow or model reference. Separate compile-level borrowing checks must verify output references never mention work.

For new refusal retain the proposal7 fixed8192 shared-source default-bound discriminator, placed in this actual detached table's current cell under the same empty input. All shared identities, old admission/setup, reached selected Body dispatch, independent complete B sum and actual new namespace demand must qualify first. It is not an automatic guarantee of default refusal. If setup or the default-bound premise fails, preserve an unqualified result and return to Root design disposition without changing the count/literal. Lower-only private limit/poison controls remain mechanical tests in the owning lower module, not an external test API. No cfg(test) dependency hook, new feature, quota setter or generated Source is invented. A healthy fixed-table counterpart must pass before public failure credit.

Place the new exact factory/dedup arithmetic rows inside the existing lower document::tests::fx405_capture_demand_and_priority body, and public detached-table healthy/default-bound/error counterparts inside existing integration fx405_source_work_and_sticky. Existing layout table::tests::nested_tables_remain_recursive_cell_blocks and intrinsic-width tests are additional affected existing carriers for local context/acceptor/trial observations, not new F405 selectors or a new binary. Instrument each owner in its actually compiled local test crate. A lower dependency does not acquire cfg(test) counters merely because an integration/layout test is active, so do not assume cross-crate private access or add a public observer. Combine independently actual lower primitive observations with actual local transport/gate observations and public outcomes. All affected checks require separate Root grants.

Observe one real for_layout creator, zero per-cell/Field/trial creator calls, actual borrow-selected Table visits/slots and same account at ordinary Field validation/normalization/projection, trial passes and final TableBlock gate. Test source omission, per-cell renewal, measurement reentry to public table, in-forest double count and omitted final finish as independent sensitivities. A genuine old later error after optional Body work retains its actual exact baseline cause. Otherwise identical old-success must refuse TableBlock. Font/numbering/diagnostic partial effects remain observed, not globally declared unchanged.

## Material surface, preserved contract and remaining authority

for_layout's added Option<&CT_Tbl> is the sole public proposed callable shape change from7. Existing public layout_table and LayoutInput remain unchanged. Existing private table/engine context forwarding is necessary implementation work in already selected files. No new source file/module/trait/generic/API Source constructor, allowance, BodyContent wrapper or public per-table account flag is selected. Include the revised factory and table new resource frontier in API docs/HLD10/SemVer/F321/installed/WASM/three-host applicability. Changed table/engine/lower document private checks are in the existing source scope.

All proposal7 clean material remains byte-exact except the strictly necessary factory signature and standalone creator inventory amendments. The appendix is controlling only for D6/Q1354. Prior Native validator/template/Scoped ownership, actual glossary, all public contextual reader/writer/Revision/layout/navigation surfaces, HTML/Markdown whole output, MODEL K*B and separate Body channel remain. Keep fifteen lower files, Q1325/Q1326/T2/T3/T8/T9/A10 literals, all21 selectors/four configurations, every A1-A12/current LOCAL/original F352 A1-A9/future F339 A6/F338 A3/F362 provider-terminal and final riders unchanged.

This amendment requires a different affected pass5 by the fresh full pass4 reviewer, then Root disposition before application. It supplies no independent approval, code lease or compiler/runtime grant. Actual parser/setup/old/fixed/sensitivity/restoration, strict/scoped/static/HLD/full implementation microscope/integration/provider ancestry and installed/native/Word/schema/hash49/resource/RSS/API/SemVer/full remain due. END proposal8.


## Exact reached emission joins

The actual primitive table below is part of the proposed implementation worklist, not already available APIs. Source line references bind SOURCE-BINDINGS5.

| Current physical join | Proposed account operand and error order |
|---|---|
| document original capture admit9300 and reader-specific9345/9440 | Return actual accepted baseline and limit beside existing constructor facts. Do not recompute from later work tuple or wrapper bytes. Old Result first |
| document CT_Document main Body15409/15458 and CT_Body14881 | WordParseContext forwards parent. Actual main Start/Empty fold admits retained root record before record growth, after reached old root/admission order. Wrapper body roots never create main metadata |
| text RootAttributePlan write_record1118 and foreign alias1184 | Preserve old record admission and actual per-piece error order. New main record exact framing/attributes/declarations are funded by initial fold. No full-record debit masquerades as namespace N |
| text raw_with_external_bindings_and_map31545 | Current mandatory discovery first. Forward per-raw map and separate parent. Actual insertion helper charges its independently checked declaration sum before Vec growth. No binding insertion still checks sticky Body state before selected copy |
| text raw_with_root_bindings_and_map_in31868 | Keep read/checked escaped length and existing emission.reserve_inner_xml order. Body admit exact selected chunks after old reached reservations, before Vec::with_capacity. Map transform remains actual producer's geometry |
| foreign raw_with_root_word_binding_in32063 | Actual27-byte insertion producer transforms current map and charges same separate account after old checks. Returned map feeds second closure. No clone of unshifted input map |
| text emit_retained_roots_mapped_in31258 and final transport31394 | Actual plan/current destination controls closure. Same parent pays exact physical expansion, including25-byte second stage. Transport consumes returned map/receipt, finishes actual mapped range, then root Body finalizer remains separate |
| Drawing text_box_body1957 | Real reached capture, closure and CT_Body use same parent. Earlier invalid extent or constructor failure leaves future Body unvisited. Late failures retain already spent closures. No attempted-capture inventory allocation |
| simple result parse12046/12110/12189, ordered parse and run12250 | Initial root account persists through genuine WordFieldInput producer/cursor changes. Synthetic paragraph cannot create another owner |
| revision parse_revision_content_with_facts2120 and accepted parse2021 | Parent beside cursor/map. Old scope/admission remains. Public physical getter stays legacy, private physical_content_paragraph_mut_in receives account for real active materialization |
| revision refresh1287/1394/1410 and semantic prepare1847-2004 | Same parent independent of scoped flag. Old checker/fallback/escaping Result remain. Local candidate can change, real outer receiver install is gated |
| control optional reader2514 and Body SDT14881-15012 | Preserve old projection/measurement early None and Err-to-raw fallback. Body state separate. Returned read facts/source-map/model installation requires successful outer finalizer, not a fabricated parser success |
| run_wrapper_paragraph_in17896/17959/17988 and placeholder wrapper2037 | Preserve old resource checks and ordinary optional fallback. Active account flows into actual closure/CT_P and all generated reparse. Legacy None retains old surface |
| Body/Paragraph/Run/Table/Row/Cell/Control/property/revision/raw writers | PropertyReplayContext and BodyPublicationContext carry one shared parent, actual original scope and separate per-raw maps. New MODEL root adapters acquire once. Recursive ordinary writers do not call standalone facades |

Initial admission, staged actual dispatch, old Field checked reads, caught optional Result and external publication remain separate observations. Source/model/emission/map presence never certifies accounting identity. No map or allowance is generated to fill a missing parent. END support.


Q1339 adds direct ordered projection, standalone view/unit creators and the complete Native/HTML accepting path listed in OWNED-CLOSURE7. Existing emission primitives and their debit/error order above remain exact. No work is retroactively funded by later normalization. END joins6.


Proposal7 is controlling for the complete current Native validator/layout/rendering/glossary factory and accepting-owner topology. All selected None/current metadata and map/foreign/receipt mechanisms, old error ordering, namespace units and original acceptance below remain unchanged. No Source authority follows from new numeric endpoints. END reconciliation7.


# F405 recursive publication account reconciliation3

NONAUTHORITATIVE account-only reconciliation of f401's recursive publication proposal2. Current canonical draft11c6748d567ae996b73117861005977beb5ca66c6f8b2bfff98b8ec222cdfd84 stays untouched. Underlying Q1325 uniform None and Q1326 raw/map/receipt mechanism remain attributed to f401. I authored accounting proposal4 and its Q1330/Q1331 remediation5, and changed only the repeated account/root/control statements here. The prior bounded accounting review is historical and does not approve proposal5. This is not independent review or a second live plan.

## Selected minimum and actual scope cost

Select explicit original-input propagation through the existing substantive Publication writers, together with the existing retained-root planner at physical raw emission. Generated Word names remain destination-owned. Keep Source behavior independent and unchanged. Do not choose Source for glossary publication, localize an invented emitted Body frame, clone/reparse a whole Body to obtain scope, add a TLS original-context slot or use historical document XML after a current Body mutation.

The glossary content-loop extraction alone cannot solve this. The necessary additional existing lower writer files are text.rs, document.rs, glossary.rs, table.rs, content_control.rs, properties.rs, paragraph_properties.rs, run_properties.rs and revision.rs. Any property leaf implementation those files already delegate to must forward the same existing context at its actual call site, with no new parser grammar. This expands the previous nine-file storage scope and composes with all ten proposal5 parser migrations. It is a material private writer change, not merely passing an unused argument. No new module, file, feature flag or Source role is proposed. Existing public signatures stay, but Q1339 expressly adds the opaque work bridge and contextual Rust methods.

## Actual source facts and obligations

| Current source | Consequence for the selected change |
|---|---|
| lower document.rs15117-15194 | Body writes bare wrapper and its item adapter supplies None to Publication, ordinary public to_xml or raw write_all. Both Body wrapper and glossary wrapper must reach one substantive content core, with separate original and actual destination operands |
| glossary.rs2031-2072 | Actual docPartBody source scope surrounds a temporary Body serialization, then exact bare opening/closing stripping and offset8. Remove that intermediate envelope and fixed offset, retain actual expanded_root_wrapper opening/closing and mapping policy |
| text.rs922-958 generated_word_start_in | Publication ignores source_context when choosing generated QName, then overlays actual emitted start declarations. Preserve that destination policy. Original input cannot be smuggled into an emitted snapshot |
| text.rs23089 paragraph content_context and23294 run_source_context | Publication drops original input before descendant/property/Field writers. Retain a separate original overlay under the selected contextual route |
| text.rs23113-23146 | Complete paragraph source frames already supply actual original property input. That actual complete frame overrides inherited input, not the emitted renamed frame |
| text.rs23305-23425 | Field raw/shared/result/mixed publishers already have distinct publication_scope and source_context operands. The former is destination, the latter original. Keep them distinct and forward the original through every applicable branch |
| table.rs3965 and4943 | Cell/table derive source_context from already rewritten emitted local declarations, then discard it for Publication. Instead overlay original retained root declarations before rewriting, separately from destination scope |
| table.rs215-252 and raw property writes | write_extras_at/write_boundary and several property raw loops write direct bytes. They require actual retained-root closure under a known original context, not only a child method argument |
| content_control.rs2868-2998 | Root/content scopes, stored word_prefixes and content_word_prefixes exist, but write_content drops Publication original input and write_owned_raw_in accepts only its stored prefix list. Forward the inherited original input and overlay the actual owner-local stored scope |
| text.rs734-781 PropertyReplayContext | Already separates original from current emitted destination. check_raw only verifies meaning and write_raw only prepares foreign-Word policy. Neither injects missing declarations. Retained-root planning/emission belongs before its final meaning check and physical write |
| properties.rs291-314 and run_properties.rs1874-1978 | Scoped property naming currently depends on Source or ambient paragraph-frame state. A genuine explicit Publication original context must select that existing qualified/property-check path too. A fake paragraph-frame/TLS flag is not the operand |
| text.rs1048-1158 and1483-1555 | Actual root-record read/merger owns qualified attribute interpretation and producer-prefix rewriting. Extend that substantive merger with the explicit input layer. Do not decode/reinterpret every record in a preliminary separate reader |
| text.rs31117-31365 | retained_binding_plan and emit_retained_roots_mapped_in already plan exact per-root insertions, reject an unbound original prefix acquiring a destination binding and preserve generated insertion map pieces. Reuse them at actual raw producer sites |

All citations refer to the pinned canonical source image in BINDINGS, not a source prototype. Proposed operations below do not exist yet.

## Original and destination domains, lifetime and private interfaces

The existing source_context slice becomes a genuine original-input argument on contextual Publication calls as well as Source calls. It never becomes the generated-name source. Avoid introducing another wrapper around every writer. Preserve current public methods and existing substantive private writer methods, changing their context forwarding and owned local overlays in place.

The extracted existing-file Body interface uses the concrete BodyPublicationContext defined below: write_contents_marked receives writer, mode, mark, optional existing work and a shared context. The substantive write_body_content adapter receives item, writer, optional work and that same context. There is one selected signature, not an alternate independent original/destination overload.

The actual current Body record parser selected in Q460/Q492 returns its decoded declaration layer beside its already interpreted current record. Parse once at that selected mandatory boundary, with the same old iterator/decode/duplicate/error ordering. Its owned strings live in the caller across child and final-section emission. A Some record's actual declarations override only an explicitly real ancestor input. A missing ancestor is not inferred from a destination or historical document bytes. Actual complete child source records remain their own independent input and can close inherited facts unavailable at Body level.

For EVERY current Body with None, use the uniform existing LEGACY wrapper behavior. Do not supply an asserted Body original layer from docPartBody history. This includes parsed-then-mutated None and independently assigned equal None values. The actual wrapper remains the emitted destination, so raw bytes without child-owned input retain that actual legacy interpretation. Some supplies only its current main Body record declarations. Clearing Some to None stops that old record propagation immediately. Actual child-owned complete captures remain their own input in either case. No original_body equality, model address, mutation history, new provenance field or optional-work selector distinguishes equal None values. Wrapper readers still store None under the main-Body-only metadata contract.

Body's own writer emits its prepared current opening, enters its actual emitted scope and snapshots that destination. Glossary emits its actual expanded_root_wrapper opening, enters that actual scope, snapshots it and calls only write_contents_marked. The wrapper keeps its QName, attributes and wrapper-local declarations. Main Body data-owner/other attributes never migrate to it. Closing and marking semantics, final sectPr order and all scope restoration guards remain exact. Tracked output offsets use actual writer positions, never fixed8 or a new whole-output parse.

For typed descendants, retain existing writer signatures that already accept source_context. Their local original overlay is constructed from the parent original slice and CURRENT retained input declarations before any Publication root merge/rename. Later actual input declarations win. Generated or rewritten emitted declarations update only destination. Borrowed views into these owned local overlays last through the synchronous child writes. Nothing escapes into a model/cache, no old root record array is authority after replacement/deletion, and no immutable borrow of work spans a mutable work call.

Extend the selected ParagraphStartContext with `original: Option<&[(&str,&str)]>` and `capture: Option<&ParseCaptureWork<'_>>` in addition to its actual destination, omission and lazy-w14 facts. Its synchronous lifetime is the same reborrowed lifetime as the new PropertyReplayContext. Both actual root-record and run-root merger consumers forward that exact shared capture into proposal5's reached writer-site charges. Its two existing substantive adapters remain FieldXmlStart::root_record and RootAttributePlan::merge_run_root, plus the new Body root producer. The merger's existing record resolver receives actual input ancestor bindings before reading that record's local declarations. Local declarations override them. Capture the original local overlay while the existing record iterator is reached, before Publication rewriting. No eager second metadata interpretation or whole-record serialization is introduced. Source's early preserve-input branch and ordinary None callers retain their previous behavior.

A new contextual argument is not permission to change prefixes by text search. The merger retains actual expanded attribute names, supported QName-value policy, original opaque values and its existing producer conflict rules. A generated Word root must use a nonconflicting destination prefix after any declarations actually emitted on that root. Never bind its generated Word name to an original foreign w. A missing actual original fact retains the owning existing refusal/unknown policy. It does not authorize a new guessed binding.

## Exact metadata preparation and output operand decision

Do not leave the original child overlay as an unnamed side effect. Extend the EXISTING RootAttributePlan with a substantive complete Body-record parser in text.rs, used by Body's own opening and by glossary's assigned-Body input preparation. The selected proposed signatures are:

```rust
impl RootAttributePlan {
    pub(crate) fn read_body_record(
        raw: &[u8],
    ) -> Result<(Self, Vec<(String, String)>)>;
}
impl CT_Body {
    pub(crate) fn root_start<'em>(
        &self, plan: Option<&RootAttributePlan>, role: XmlWriteRole,
        parent: Option<&EmittedBindingSnapshot>,
        emission: Option<&'em FieldXmlEmission>,
        capture: Option<&ParseCaptureWork<'_>>,
    ) -> Result<FieldXmlStart<'em, 'static>>;
}
```

read_body_record is the mandatory complete selected current-record interpretation, not a getter that forwards another parser. It checks one exact internal Empty root record and EOF, validates current attribute/name/expanded duplicates under the selected Body policy and builds the already selected plan plus actual decoded namespace declarations in one pass. Namespace-only records remain Some. Its Vec is real owned metadata work. It is not invoked on None or arbitrary descendant raw. Body's writer prepares this once after old model admission and before its opening. Glossary prepares the assigned Some record once after its existing owner/model checks, then uses only the returned declaration layer. It never emits that plan's main Body attributes. root_start consumes a borrowed prepared plan rather than reparsing self.root_attributes. This deliberately replaces the prior proposed four-operand root_start shape, which is not currently implemented. The selected six-input merge direction is retained. root_start forwards capture to the actual prepared-plan writer. read_body_record preserves reached decoder/plan storage checks and does not pre-invoice a future emission or count an existing stored record as a new physical capture. Proposal4's exact framing/attribute/declaration writer invoices stay at their actual reached growth sites. No namespace scalar pretends to measure every metadata allocation.

For contextual typed Publication root records, change the EXISTING substantive merge_root_attributes and push_root_attribute_record_in result to `Result<Option<Vec<(String,String)>>>`. The optional result is the actual decoded source declaration layer from that existing record/plan interpretation, before Publication producer rewriting. FieldXmlStart::root_record and RootAttributePlan::merge_run_root forward that concrete result to their owning typed writer, where it is overlaid on the explicit parent input before child emission. The merger still does the actual attribute/resolver/rewrite work, so this is not another parser or a forwarding-only construct. Source and old context-None callers keep None result, their old operation order and no new overlay allocation. Actual contextual Publication callers consume Some, including an empty local declaration layer that leaves the parent unchanged. The result is not a Source token and is not cached.

The existing RootMergeInput::Record resolver is initialized with the actual supplied input ancestor before the current record events. Actual local declarations then shadow it. Plan input already has its actual resolver and uses the same merge policy. Do not initialize this resolver with destination bindings. Interpret later source-local values only at the old reached merge stage, after prior iterator/namespace/root errors. Root/plan declaration output is collected during that same reached interpretation, not through an eager duplicate whole-record reader. Any necessary metadata ownership/byte allocations are charged at their actual sites, including short-circuit/error paths. Generated destination declarations do not enter the returned original overlay.

This is the complete proposed operand bridge. The exact source types remain unavailable until normal approved implementation. It does not rely on an unpublished F362 terminal method, a Source role, an ambient original-scope slot or a zero-cost metadata claim.

## Complete recursive forwarding dispositions

| Writer boundary | Original overlay and output rule |
|---|---|
| Body child/final sectPr | Convert actual decoded Body input to borrowed views once. Same layer reaches Paragraph, Table, Control, raw direct child and final section. Model admission stays before publication. Work=None creates only the same genuine model-field writer work required by each ordinary current entry, not an account from output |
| CT_P::write_xml_core_in | Read its existing complete paragraph namespace frame and original root record in current order. Complete actual source frame dominates the inherited layer. Otherwise local original declarations shadow parent. Keep original context for Publication content instead of :23089's Source-only gate. Empty paragraph remains generated destination-owned and does not fabricate retained payload |
| Paragraph content/boundaries | Properties, ordinary runs, equations, comment/bookmark ranges, empty/preserved hyperlinks, controls, revisions, ruby and extra_xml all receive the current original overlay at their actual invocation. Existing physical boundary order and source-map alignment remain unchanged |
| Hyperlink | Extra_attributes declarations overlay original input for the enclosed runs. Its generated Word and relationship names use the actual destination and existing safe_hyperlink_name policy. Unmodeled retained names/values retain their actual input interpretation. Closing preserves the actual opening plan |
| Run and properties | Overlay actual retained run-root/property declarations before writing descendants. A contextual Publication chooses the existing dynamic qualified property naming/check path explicitly. Do not toggle Source or synthesize paragraph-frame state. PropertyReplayContext retains original meanings independently of generated names |
| Field/shared raw and mixed runs | Keep actual Field-owned scope/occurrence/capture context and original run scope distinct. The Field's own complete actual capture wins for its retained raw roots. Parent original input supplies only missing true inherited context. publication_scope remains the actual emitted destination. No extra effective getter, cached owner projection, normalization, Source creation or checked read is used to recover bindings |
| CT_Revision | Actual retained parse_word_prefixes/raw source remains the revision's own input. Overlay only truly inherited parent gaps, not destination bindings. Existing source/semantic parsing and first errors remain. Do not strip revisions or use a whole-raw replacement to avoid the scoped writer |
| Table/Row/Cell | Overlay each actual original root record before merge, retain that layer through child/property/boundary recursion in Publication. Remove only the context-drop gates, not their role-specific QName/model rules. write_boundary/write_extras_at and raw property loops receive role, original and existing emission rather than unconditional write_all |
| CT_Sdt root/content/type | Root extra_attributes/word_prefixes and content_attributes/content_word_prefixes define separate original layers. write_content forwards the actual content layer to all seven SdtContent variants and physical revisions. write_owned_raw_in uses borrowed original bindings, not only a conventional prefix list. Its old source behavior remains separate |
| Property leaf helpers | Existing source_context/PropertyReplayContext propagates through typed pPr/rPr/table/control properties. Replace actual raw write_all loops with the same contextual retained-root writer path. Generated known names/values stay modeled. Foreign/opaque raw retains exact nondeclaration bytes and local shadows. Style/default/legacy callers with None stay on their current path |

No typed child is assumed self-contained merely because current parsed examples often close namespaces. Independently cover authored/mutated raw content and current root metadata replacement. The forwarding inventory includes every bypass above. Root's independent review must assess the expanded private scope before it can be applied.

## Q1326 concrete shared account and mapped raw boundary

ParseCaptureWork is the shared borrowed separate Body admission view from proposal5, not an independently approved mechanism. It borrows the genuine independent/scoped Body mutex, never NormalizedOutputWork. PropertyReplayContext remains Copy-compatible and stores only borrowed references/options and policy values. No account borrow escapes into a model, FieldXmlEmission or persistent map. MODEL capacity is actual held input acquired once, not old output allowance.

Replace this proposal's earlier independent original/destination arguments at Body/content boundaries with one concrete synchronous grouping in existing text.rs. Both actual wrapper owners and the raw/typed content adapter consume it:

```rust
#[derive(Clone, Copy)]
pub(crate) struct BodyPublicationContext<'a> {
    pub(crate) original: Option<&'a [(String, String)]>,
    pub(crate) destination: &'a EmittedBindingSnapshot,
    pub(crate) capture: Option<&'a ParseCaptureWork<'a>>,
}
#[derive(Clone, Copy)]
pub(crate) struct PropertyReplayContext<'a> {
    pub(crate) role: XmlWriteRole,
    pub(crate) original: Option<&'a [(&'a str, &'a str)]>,
    pub(crate) foreign_word_namespace: Option<&'a str>,
    pub(crate) emission: Option<&'a FieldXmlEmission>,
    pub(crate) capture: Option<&'a ParseCaptureWork<'a>>,
}
```

write_contents_marked becomes `(writer, mode, mark, work, context: &BodyPublicationContext<'_>) -> Result<()>`. write_body_content becomes `(item, writer, work, context: &BodyPublicationContext<'_>) -> Result<()>`. These are existing-file substantive producers, not forwarding wrappers. The grouping avoids an independent eighth operand. Original declaration storage, destination snapshot and account owner outlive the synchronous call. Child contexts reborrow their actual original overlay and forward the SAME capture reference. They do not need a mutable account borrow across mutable work calls.

Change existing private CT_P::write_xml_core_in to `(writer, para_id, context: &PropertyReplayContext<'_>, work: &mut WordOperationWork) -> Result<()>`. Its content/mapped-content producers retain the actual extra_maps operand while receiving this context instead of separate role/source/emission operands. CT_Tbl/CT_Tr/CT_Tc and CT_Sdt::write_xml_role_in similarly receive `(writer, context, work)`. Their substantive bodies, admission, child order and existing Source versus Publication policies remain. Public to_xml/other public signatures do not change. Existing private property/section/revision methods that already receive PropertyReplayContext forward its capture. Other existing property entry seams replace their role/source/emission tuple with that context where needed, with real accounted parents forwarding Some and legacy nonaccounted adapters constructing capture=None. This is a finite private migration within the same fourteen recursive-publication files plus proposal5's concrete math storage addition.

An incidental WordOperationWork or FieldXmlEmission does not prove an active account. Genuine checked MODEL entries acquire their actual held forest once at proposal5's old-prefix frontier. Standalone normalize carries owned state beside Option<plan>, including no-plan finalization. Independent MODEL public serializers reaching the new mechanism acquire their whole actual entry forest. Initial/scoped roots retain their genuine separate capacity. Legacy nonaccounted getters retain None and old surfaces. A supplied parent can never be erased or replaced by work, map, original context or output-derived authority.

### Substantive mapped receipt owner and complete current caller migration

Move the existing body of WordOperationWork::mapped_source_record at current text.rs5056-5082 onto FieldXmlEmission, whose actual output Arc at text.rs5504 is the same ledger. Remove the old private method and migrate all callers, rather than adding a forwarding-only wrapper. The selected proposed signature is:

```rust
impl FieldXmlEmission {
    pub(crate) fn mapped_source_record<'raw>(
        &self, raw: &'raw [u8], map: WordSourceMap,
    ) -> Result<MappedFieldTransport<'raw>>;
}
impl MappedFieldTransport<'_> {
    pub(crate) fn finish(self) -> Result<()>;
}
```

The moved method performs the actual pointer-range checked arithmetic, replaces MappedFieldRange on self.output, retains the previous range and returns the existing guard holding an Arc to that SAME output ledger and a borrow of the actual raw allocation. Its guard lifetime depends on raw, not &self. A temporary emission handle therefore may return this guard safely, with no temporary account borrow. It adds no new Arc backing allocation or Source receipt. Legacy guard Drop keeps its existing restore-previous behavior. No allowance, emitted counter, input registration or capture limit is reset.

finish is a substantive synchronous consumption check used by the NEW raw bridge and mapped final retained-piece transport. It validates that the active actual range end and consumed length equal this guard's exact raw extent after writing, then Drop restores previous state. A mapped write into an ordinary Vec which never consumed that ledger range cannot silently claim mapped output. Its selected private cause is InvalidValue("mapped raw publication did not consume its actual output range"). This adds an owning refusal only to a contradictory new mapped bridge, not a public valid-input policy or an automatic legacy no-account error. Existing unrelated legacy RAII clients retain their prior Drop semantics. The new bridge cannot use successful Drop alone as evidence.

The complete current moved-method call census is13 sites,11 production and2 existing tests. Resolve an existing actual emission where present, or derive the same metadata-only emission handle from the already genuine work without creating another ledger:

| Current text/caller | Exact migration |
|---|---|
| text.rs5019,5053 | Existing mapped_field_transport/mapped_inline_field_transport association remains exact. Call self.field_xml_emission().mapped_source_record with the already selected actual raw/map. Guard outlives that temporary handle through its output Arc |
| text.rs23974,24000,24016 | Actual Field raw, no-plan and produced-map branches use their existing emission. The produced branch uses ONLY the actual returned produced_map, never the original map after insertion |
| text.rs24860 | Recipe-updated record keeps its actual existing computed source_map and direct-source condition. Use actual emission metadata. Avoid a second live old-map guard around a transformed record |
| text.rs30663 | ParagraphBoundary gets its actual aligned extra_maps entry and new context. Contextual raw closure passes it into the NEW bridge, which owns the resulting mapped guard. Legacy unchanged transport uses its actual emission without fabricating a map |
| text.rs31394 | Existing write_retained_roots_final_transport uses its already supplied emission and actual per-piece map.slice(...).word_only. Drop the redundant work from its map operand, so it becomes Option<&WordSourceMap>. Each actual transported piece owns its mapped guard through write and finish. Generated declaration pieces have no copied input map |
| revision.rs1467,1502 | Source retains its actual read-context map. Publication consumes emit_retained_roots_mapped_in's returned mapped value. Same work output Arc and existing retained-revision/prepaid scope, no new Source role |
| content_control.rs1856 | Actual inline retained-run publication uses returned mapped output and its genuine work emission, including the present helper call which supplies emission=None for buffer production. Buffer-production None does not mean absent receipt owner at final transport |
| text.rs33334,33353 | Existing nested sink coordinate test uses the same actual emission ledger. Preserve its current text/event/offset/output-demand expectations |

Glossary has no current mapped_source_record call. Its tracked serialize_doc_part_body at glossary.rs2039 uses template_word_record_output, and GlossaryXml::append/append_slice/append_retained at :50/:64/:98 carry its actual map/events. The NEW Body raw bridge runs inside that SAME tracked output. Its consumed map and events emerge from into_word_parts and enter the existing GlossaryXml unchanged. It does not replace the whole result with a generated map or discard returned coordinates.

### Exact per-raw map and transformation signatures

Do not store one map on a reusable property context. The raw operand's actual map is passed per invocation:

```rust
impl PropertyReplayContext<'_> {
    pub(crate) fn write_raw<W: std::io::Write>(
        &self, writer: &mut Writer<W>, raw: &[u8],
        raw_map: Option<&WordSourceMap>,
    ) -> Result<()>;
}
pub(crate) fn prepare_raw_with_word_override_in<'raw>(
    raw: &'raw [u8], foreign_word_namespace: Option<&str>,
    emission: Option<&FieldXmlEmission>,
    raw_map: Option<&WordSourceMap>,
    capture: Option<&ParseCaptureWork<'_>>,
) -> Result<(Cow<'raw, [u8]>, bool, Option<WordSourceMap>)>;
fn raw_with_root_word_binding_in<'raw>(
    raw: &'raw [u8], namespace: &str,
    emission: Option<&FieldXmlEmission>,
    raw_map: Option<&WordSourceMap>,
    capture: Option<&ParseCaptureWork<'_>>,
) -> Result<(Cow<'raw, [u8]>, bool, Option<WordSourceMap>)>;
pub(crate) fn emit_retained_roots_mapped_in<'raw>(
    raw: &'raw [u8], plan: RetainedRootPlan<'_>,
    emission: Option<&FieldXmlEmission>, raw_map: Option<&WordSourceMap>,
    capture: Option<&ParseCaptureWork<'_>>,
) -> Result<(Cow<'raw, [u8]>, bool, Option<WordSourceMap>)>;
```

These are proposed changes to existing substantive functions, not currently callable signatures. The foreign helper already computes actual insertion at current text.rs32063 and length at32065. If no foreign override is needed, preserve Cow::Borrowed and forward only that unchanged raw map with the existing per-consumer word_only policy. If insertion is needed, require raw_map.len==raw.len when provided. Construct its actual output map as input.slice(0..at), generated(exact inserted length), input.slice(at..raw.len), using the same actual at/escaped-length producer. Preserve current word_only stripping where that consumer already requires it. The exact original transport ranges and Word metadata remain, while inserted declarations are Generated. No equal new buffer acquires original authority. Do not call the old two-result helper and clone the unshifted map afterward.

The new map transform is the same concrete piece operation already used by current raw_with_root_bindings_and_map_in at text.rs31930-31975 and emit_retained_roots_mapped_in at31258. It is performed at the real foreign insertion producer, not a second parser or guessed output-difference transform. Existing Reader/checked-length/old emission reservation errors stay in their reached order. Account actual inserted namespace bytes through shared capture AFTER those old reached checks and BEFORE Vec growth. Return the map for the actual produced allocation. EOF/no-root/no-change retains exact old policy and sticky checks. Invalid supplied map uses the existing owning map-length/error path before map slicing/expanded allocation, never a fabricated all-generated replacement.

The retained-root emitter similarly finishes a supplied sticky account at entry, preserves existing map/plan validation and old emission reserve order, admits the exact actual declaration expansion before allocating its output, and returns the third transformed map. A roots-empty path has zero inserted bytes and no new buffer, but checks sticky state before map cloning/return. It does not count a whole raw length as namespace expansion or reset earlier foreign insertion demand. Repeated physical buffers each pay their own actual expansion. No Source registry, read, reparse or quota is created by either helper.

write_raw performs the old foreign preparation under this explicit account/map, then plans the contextual original-versus-actual-destination closure on those actual produced bytes. It passes the FIRST returned map into the retained-root emitter and uses ONLY the SECOND returned map for final transport. With a supplied map but no actual emission receipt owner it refuses with InvalidValue("mapped raw publication requires its actual output writer"). It installs mapped_source_record on the final actual Cow allocation, enters only that final buffer's actual prepaid receipt when supplied, performs the physical write, then calls mapped_guard.finish. The allocation and borrowed map/guard remain alive until synchronous write/finish completes. A genuine helper/prepaid result cannot prepay an unrelated buffer. Earlier separately allocated intermediate buffers remain actual demand, with no refund or transferred credit.

When no original context exists, preserve uniform legacy raw interpretation, but still forward an active account and actual map through any already required foreign preparation/transport. original=None is not capture=None or permission to discard map. With no supplied map, the bridge produces no invented one. Existing writer capture may observe actual registered raw ranges in its normal way. Missing mandatory upstream correspondence remains its existing owning failure, never generated Source enrollment.

### Finite signature and context constructor closure

The only current direct callers of prepare_raw_with_word_override_in are PropertyReplayContext::write_raw and write_raw_with_word_override_in at text.rs761/30931. The latter becomes the same substantive legacy/Source adapter with explicit optional map/account operands and final returned-map consumption. Its current callers text.rs11729,24024 and revision.rs1518 forward actual parent context/map. genuine no-account legacy entries pass None. Root-bindings foreign tests at text.rs37673/37681/37691 preserve the exact old no-account byte and reservation assertions with the two new None operands and third result.

Current mapped retained-root emitter callers are revision.rs1491, content_control.rs1849, text.rs24008 and its no-map adapter at31254. All receive the same supplied capture. Current no-map adapters keep their genuine legacy None behavior and may not be used internally to erase an active parent. New contextual raw callers go through write_raw or the streaming final transport, not a separate engine. Map call sites remain glossary/revision/control/text. Table/property/body raw clients that have no stored map pass None explicitly. if their actual existing work capture returns a genuine per-raw map, pass that exact returned map, not a new fabricated original or old unrelated map. Actual tracked positives must show nonempty borrowed input metadata, not map.is_some alone.

There are12 current PropertyReplayContext initializers: paragraph_properties.rs2112/2329/3002/3131/3179, document.rs12793/13602/13744/13909 and run_properties.rs1838/1860/3005. Active paths forward the same separate Body capture beside original/emission. True independent MODEL serialization creates its owner before these contextual constructors. Legacy nonaccounted paths retain None. Original/map presence never chooses accounting. No output-ledger view replaces a parent.

Standalone ordered_normalization_plan(None) preserves absent owner, model admission and normalization-work prefix, then acquires actual held MODEL capacity before the display predicate. It returns optional plan AND optional owned separate mutex. None plan still checks before pending=false. normalized_from_plan reborrows that same owner through child normalization/writer/reparse. Old model_field creation remains later. Inherited paths return no new owner and never finish or replace the parent's account.

## Q1325 paired current-value and deletion controls

Use a parsed glossary wrapper `<q:docPartBody xmlns:q="W" xmlns:a="urn:F405:destination" data-owner="glossary">`, substituting actual W. Begin with two independently parsed entries with identical wrapper bytes and identical original_body values. Change the first entry's public current body in place to content RawXml(`<a:keep a:k="v"/>`), root_attributes=None and sect_pr=None. Assign the second entry an independently constructed equal CT_Body with exactly those current values, including sect_pr=None. Assert current Body equality before serialization. Both must emit the SAME actual legacy wrapper interpretation, element/qualified attribute URI urn:F405:destination. Neither may assert the wrapper as an original Body record or choose from mutation history. No None path is required to invent local closure when no true child original exists.

For each ordinary/tracked wrapper Start/Empty form, set current Some record `<rdocxRootAttributes xmlns:a="urn:F405:input"/>`. The child must resolve to urn:F405:input through actual emitted local closure, while wrapper remains q/Word, data-owner glossary and destination a. Replace Some with `<rdocxRootAttributes xmlns:a="urn:F405:replacement"/>` and require replacement, not the old input. Clear Some to None and require destination again. Compare this cleared value against an independently assigned equal None value in another identically parsed entry. Outputs and expanded meanings must match regardless of earlier histories. Keep the raw child unclosed in this discriminator, so child self-containment cannot mask the Body selection.

Repeat with child-local `xmlns:a="urn:F405:leaf"` and with a genuinely parsed complete paragraph input frame carrying a=urn:F405:leaf. Those actual child-owned complete captures remain leaf under None, Some, replacement and deletion. Do not strip them to force the parent rule. No main Body data-owner or root attributes leak onto docPartBody. Wrapper readers continue to return None even when their own wrapper has attributes. Existing Body default section behavior is not silently changed: the equality pair sets sect_pr=None explicitly on both values. Include default/Clone/Eq/current replacement, deletion and independent fresh reopen. Expected expanded meanings are these fixed literals, never a future serializer projection.

## Q1326 actual map and shared-account literal controls

Two existing genuine tracking routes are separate controls. First, follow the existing text.rs33265-33366 test's actual current/frozen CT_Text pair, WordOperationWork::template_word_source_output, inner new_source_record_output and returned into_mapped_parts. Freeze the actual raw wrapper as `<w:smartTag x:note="v"><w:r><w:t>A&amp;B</w:t></w:r></w:smartTag>` with original w=W,x=urn:F405:input and destination w=W,x=urn:F405:destination. The typed text is current `A&B` paired with its distinct actual frozen text, not a text search that asserts owner identity. The emitted inner map must contain the actual Word event with decoded range0..3, encoded exact7-byte A&amp;B range. A generated map alone, map.is_some or entirely_original=false is insufficient. The contextual closure inserts literal ` xmlns:x="urn:F405:input"`, exactly25 bytes. Freeze the original lexical A&amp;B start from the explicit fixture before execution. Its final event shifts by25, its decoded range and literal frozen owner remain exact, and inserted declaration positions have no copied Original authority.

Second, in existing document.rs tests call the ACTUAL private admit_word_input(WordXmlInput::Contiguous(raw), prefixes, None, None) at document.rs9489 on this same frozen raw input with real inherited w/x declarations. Consume its returned AdmittedWordSource.source_map, the ordinary admitted input map at document.rs10212. Both are already accessible inside document::tests without a new getter. Assert nonempty original_pieces BEFORE closure from that returned actual map, not by calling WordSourceMap::original on a constructed string. This is the same admitted map supplied to current readers, not a fabricated cursor or Source enrollment. Carry that same returned map through the new transform and real mapped writer. Preserve transport slices where current policy permits, while any required existing word_only conversion strips Original deliberately. Assert that declared generated insertions have no Original interval, final map length equals final bytes and actual consumed mapped receipt is complete. This control distinguishes genuine returned input from Word-only metadata. It creates no Source object or permission from bytes. The admitted whole fixture has initial Original range0..raw.len, fixed from the literal input before execution. Rejected admission is a setup frontier and cannot earn map-preservation credit. If its actual consumer already strips Original, preserve that policy and assert nonempty Original on its genuine input, plus actual retained Word/output custody after stripping, rather than weakening or bypassing word_only to satisfy an assertion.

A separate foreign preparation fixture is raw `<w:keep x:k="v"/>`, foreign w=urn:F405:foreign and original x=urn:F405:input against canonical destination w=W,x=urn:F405:destination. Existing foreign preparation inserts literal ` xmlns:w="urn:F405:foreign"` before the Empty close, exactly27 bytes. The subsequent retained-root stage inserts literal ` xmlns:x="urn:F405:input"` using the first returned map. Independently freeze both literal lengths and actual insertion offsets in the literal bindings. Assert both intermediate/final exact bytes, expanded foreign element/x attribute, order and each stage's returned map pieces. The second stage may not reuse a clone of the pre-foreign map. For this exact two-stage fixture, namespace-expansion increments are27 then25, cumulative27 then52. Under an actually enabled existing emission with both prepaid results true, existing normalized emitted-byte increments remain44 then69, cumulative44 then113, separately from capture_spent. Assert those real setup predicates first. A disabled/failed setup is not support RED. Repeated emission pays each physically produced expansion, even when bytes or bindings repeat. No two-stage bytes become an input Source receipt.

Account controls use genuine independent MODEL/XML and shared scoped Body owners. Held input fixes MODEL capacity independently of old normalization allowance. No-plan state and real mutation finalizers are observed. Supplied parent remains active despite a larger old output allowance. Scoped roots borrow the existing identity's separate Body mutex under short locks. No old refused input changes. Legacy None retains its old permitted surface without becoming Source authority. Proposal5's separate-channel, capacity and old-result vectors replace proposal4's conflicting observations.

For deterministic refusal an existing-module private test may lower ONLY its actual test-owned separate Body capture_limit to one byte below independent namespace demand, without changing baseline/spent or old normalized allowance. This is a preallocation sensitivity, not default-budget public RED or a new quota. Observe prevented growth, exact parent identity, sticky zero-insertion behavior and no renewal between actual foreign/retained stages. Existing old normalized reservation controls remain separate and unchanged.

Additional strict controls: actual map-length mismatch retains the existing map-length cause before expanded allocation. Supplied map without an actual emission owner gets the selected owning refusal. Supplied map written into a plain Vec does not consume the real output ledger and finish must refuse. Same logical bytes from a different unregistered allocation do not gain a valid range. A valid actual mapped sink must pass and preserve literal event offsets and demand. These negatives are new contradictory private bridge cases, never constructor/setup credit or a waiver of old valid legacy behavior. All assertions use actual returned maps/receipts, actual root/attribute order and pre-fixed lexical bytes. No map is reconstructed by inspecting final output.

## Complete literal T2 and T3 cohorts

Use W=http://schemas.openxmlformats.org/wordprocessingml/2006/main and the literal factory envelope `<w:document xmlns:w="W"><w:body>` + payload + `</w:body></w:document>`. Substitute W before freezing bytes. The real existing generated factories establish owner/payload geometry. Do not assign a fake association to an imported string. Each positive must run both byte and scoped routes, using actual delivered retained-contribution facts.

T2 cases: zero payload from a genuine zero replay returns None and appends nothing. Independent initial package inventory of the identical lexical envelope remains unknown and uses the old empty error. Missing owner uses the existing no-main-body error. Wrong root/namespace, a body range shifted one byte, payload crossing its close, wrong containing owner and reused geometry after an unrelated splice use the old route/error, never None. A nonempty `<w:p/>` payload returns Some of that exact selected item. Adding direct `<w:sectPr/>` blocks zero/gap proof before the existing selector filters it. It retains the current ordinary section policy. No include_final_section_properties flag is changed.

T3 positive no-element payload literals are ` `, `\t\r\n`, `<![CDATA[ \t]]>`, `&#32;&#x9;&#xA;&#13;`, `<!--F405 gap-->`, `<?f405 gap?>` and their ordered concatenation. Their full selected bytes return Some exactly, including numeric spelling and parser-yielded miscellaneous events. This is Q520's disclosed parser-fidelity policy, not a new XML validator. Zero payload alone returns None. Retained contribution is derived from actual successful gap/copy append, not initialized false for the test.

T3 negative literals are `X`, `<![CDATA[X]]>`, `&#65;`, `&unknown;`, `&#160;`, `<w:p/>`, `<w:sectPr/>`, `<x:keep xmlns:x="urn:F405:opaque"/>` and `<w:footnoteReference w:id="1"/>`. Any physical Start/Empty prevents gap-only success before section/Item filtering. Numeric non-S, unknown references, non-S Text/CData and uncertain coverage preserve the actual existing selected scanner/owner/error route. A malformed close `</bad>` retains the actual reader error. It is not converted to None. Freeze original current error Result for each refusing literal independently before mutation, not a broad is_err assertion. If an element is actually an ordinary selectable Item, assert that exact nonempty existing route instead of inventing a refusal.

## Complete T8 and T9 namespace/error cohorts

Use two actual objects: main Body input `<w:body xmlns:w="W" xmlns:a="urn:F405:input" data-owner="main">`, and destination `<q:docPartBody xmlns:q="W" xmlns:a="urn:F405:destination" data-owner="glossary">`. Input raw `<a:keep a:k="v"/>` must remain expanded input URI at its element/attribute after actual glossary serialize/reopen. Wrapper stays q/Word and data-owner glossary. No nested Body or main attribute graft. Repeat ordinary/tracked, Start/Empty wrapper and assigned-current-record replacement/deletion. Empty wrapper expansion is actual wrapper policy, not a generated Body envelope.

Repeat with local child `xmlns:a="urn:F405:leaf"`, explicit default input/destination conflict using `<keep plain="a:literal"/>`, child `xmlns=""`, foreign `<a:sectPr a:id="raw"/>`, and originally unbound `<z:keep/>` with only destination z. The last retains the existing planner cause `retained raw XML unbound prefix would acquire a namespace`. Every successful leaf asserts actual expanded URI, unqualified attribute semantics, exact opaque value/order/entity bytes and ordinary reopen. Do not infer QName authority from the arbitrary value a:literal.

Place the same opaque atom independently inside actual Word paragraph, run/property, table cell, block control and complex cached Field result. Add two differently bound sibling owners, a nested local shadow and a real supported child mutation, preserving the exact Field instruction/cached semantics and current content order. Include retained `mc:Ignorable="a"` and known qualified-name attribute values under real declared mc, not a custom attribute guessed to be QName-valued. These distinguish actual original propagation from raw-body-only repair and generated-prefix coincidence.

T9 six historical root/Body value rows are root bad+Body bad, root bad+Body good and root good+Body bad, each with Start and Empty Body. Fix root attr `root="&rootBad;"`, Body attr `body="&bodyBad;"`, good values `ok`. After unchanged old admission, root bad must retain the actual original root-owned error in both bad-root cases. Only root-good/Body-bad reaches the new actual Body-owned error. Body census defers only its selected new value interpretation, never an earlier iterator/namespace/pool/arithmetic/resource error. The actual mandatory Body parser supplies its own Result, not a stored census Err or string classifier.

Additional T9 controls: duplicate expanded Body attribute using a/b bound the same URI, unbound qualified Body attribute, valid root/Body followed by originally unbound raw z gaining a glossary destination z, earlier bad root with that later raw competitor, and earlier real capture refusal with that later competitor. A good earlier prefix must actually reach the late owning error. Preserve exact old enum/cause by separately frozen direct old callable baseline for old errors. New Body-only errors use its selected mandatory root-record interpreter. A failed constructor/setup cannot earn semantic RED. All callbacks/held receiver/package/model/current-root and scope-guard snapshots remain unchanged on actual failure, and a separate independent valid retry must work without a reset hack.

## Joined A10 and finite command/source closure

A10 includes all recursive metadata/namespace planning above plus proposal5's attempted/final capture vectors, not merely Body root bytes. Required instrumentation is at actual primitive/loop/allocation sites: original-overlay entries/bytes, raw input visits, root insertion count/bytes, actual source-map piece transport, typed text-box dispatch/result, root record growth, alias second record, namespace_spent/capture_limit/refused, old model/copy/callback counts and unvisited later branches. Repeated physical emissions pay repeatedly. No constant fake counter, one selected model owner or final-byte-length proxy proves work. Actual build-bound timing/RSS remains final debt.

Add these finite tests in existing modules, as proposed bodies only:

- Native document::tests::fx405_generated_body_optional_boundary_keeps_unknown_owner_errors, T2 byte/scoped.
- Native document::tests::fx405_generated_body_gap_events_preserve_exact_payload, T3 byte/scoped.
- Lower document::tests::fx405_body_opening_preserves_root_and_late_error_order, T9 six plus genuine late competitors.
- Lower glossary::tests::fx405_glossary_keeps_assigned_body_input_separate_from_wrapper, T8 raw/typed/replacement/ordinary/tracked.
- Lower text::tests::fx405_recursive_publication_preserves_original_namespace_domains, property/run/Field/raw and map custody.
- Lower document::tests::fx405_capture_dispatch_accounts_attempted_and_final_records, joined proposal5/A10 vectors.
- Lower glossary::tests::fx405_equal_none_and_current_some_body_policy, paired current None/Some/deletion values.
- Lower text::tests::fx405_raw_publication_forwards_maps_and_shared_accounts, actual Word map receipts and independent/scoped/legacy-None controls.
- Lower document::tests::fx405_actual_input_map_survives_raw_publication, genuine existing admitted input map and final receipt, no synthetic Original grant.

These module enclosures exist at Native document.rs61253, lower document.rs15944, text.rs32674 and glossary.rs2146. No root test receives a fictional module prefix. Preserve the sole plan's original fx405 A1-A12 names and all existing requirement mappings. Existing regression_test and integration_test remain carriers for their originally planned public/template/callback/package tests, not replaced by these private groups.

Commands are prospective, never execution permission. Pin /Users/atulsharma/.rustup/toolchains/1.97.1-aarch64-apple-darwin/bin/cargo only after reauthenticating the actual installed pinned path at grant time. Require RUST_MIN_STACK=8388608, --locked --offline --jobs 2 and one unique claimed F405 target. The lower batch is `cargo test -p rdocx-oxml --all-features --lib --no-run --message-format=json`. Native private batch is `cargo test -p rdocx --all-features --lib --no-run --message-format=json`. Existing public carriers use `cargo test -p rdocx --no-default-features --test regression_test --no-run --message-format=json` and the corresponding `--test integration_test`, matching the current sole draft. Append the same locked/offline/jobs flags to each. These configurations still require actual successful build proof, not static availability claims.

For each actual artifact, authenticate claimed manifest path, kind/name, test profile, actual features, successful build-finished and executable. Copy/hash before use or overwrite. Every exact selector needs a sole positive catalogue from that copied executable before its body, with --exact --list and --exact --nocapture --test-threads=1 respectively. Catalogue/build/setup abnormality stops dependent bodies. Record every individual T2/T3/T9/A10 row and first frontier. Native supported-feature failures must be classified, never treated as product RED. No whole-workspace/Word/hash/installed oracle per worker.

## Reconciliation and remaining acceptance

The proposed compound amendment is this recursive publication mechanism plus proposal5, retaining all A1-A12/T1-T12 and ten parser migrations. Complete private held storage adds existing math.rs, giving fifteen lower files instead of fourteen. The public Body field source break, all construction/currentness/frame/swap/rollback migrations and private six-input merger remain. Future F362 terminal is not a callable dependency.

This is not implementation or approval. Different full review must assess canonical draft, reconciled publication and proposal5 together. Account-only reconciliation here is mine, while f401 authored the underlying Q1325/Q1326 publication remedy. Prior bounded reports do not approve this union. All genuine LOCAL, actual OLD/FIXED/sensitivity/restoration, scoped/HLD/microscope/integration and inherited/future/final installed/native/Word/schema/hash49/resource/SemVer/full riders remain unearned. END proposal3.


## Q1339 direct projection and actual accepting seam

The exact work representation, same scoped identity exporter and Native/HTML borrowing are in Q1339-Q1348-Q1349-PROPOSAL7 and OWNED-CLOSURE7. They supersede any private-only/no-public-context assertion in prior support. Original/destination contexts, Q1325 current None policy, Q1326 map transforms/receipts and all literal/command/source duties above are unchanged. A cursor/map None cannot remove this account. Generated internal reopen inherits, never renews capacity. END publication4.


Proposal7 is controlling for the complete current Native validator/layout/rendering/glossary factory and accepting-owner topology. All selected None/current metadata and map/foreign/receipt mechanisms, old error ordering, namespace units and original acceptance below remain unchanged. No Source authority follows from new numeric endpoints. END reconciliation7.


# F405 proposal7 creator and acceptor controls

All controls are prospective, UNCOMPILED/UNRUN. Extend the existing21 F405 bodies/four configurations and separately run the existing affected HTML/layout carriers when Root grants. No controller or compiler runs in this authoring phase. LITERALS7 supplies exact lexical/storage operands and preconditions. CALLERS7 is discovery evidence, not runtime coverage.

| Cohort | Actual creator/input and continuation | Independent acceptance discriminator |
|---|---|---|
| Native validator only | Actual main document/notes/comments/glossary plus selected held Word XML slots, after old typed-resource prefix | Old direct standalone validator Result preserved, one acquisition, every real preflight gets that work, finish before independent Ok |
| Continuing staging/save | Validator returns owner rather than discarding it, before candidate creation and all current-field preparation | One identity through validator, candidate, glossary, mapped/current writes, generated reopen and actual output/cache/package commit. A child factory call is a sensitivity failure |
| Native template | Same actual input MODELed before semantic preflight, then consume Owned Mutex in seven-input numeric-parent constructor overload | Observe one actual move, unchanged capacity/spent/refusal/poison, original admission/identity checks unchanged, same operation Arc after export. Original registration does not enlarge inherited MODEL Body capacity |
| Scoped independent counterpart | Original existing standalone Scoped constructor | Genuine existing union/baseline prospective commit unchanged. No forced MODEL replacement, no Source created from numeric work |
| Illegal handoff | Already Scoped view or private borrowed view in new overload | New owning state-unavailable Err, no operation or receiver publication, no numeric reset. This is a contradictory new API use, not public support RED |
| Native layout cache miss | Original Native document forest before build_layout_input, actual lower contextual readers and engine hook | Same parent through actual registry/ordinary Field/notes/semantic Revision/late textboxes and final Native/Engine caches |
| Native layout cache hit | Same currentness test and actual cached layout | Healthy same cached Arc. Supplied refusal/poison cannot return cached success. No acquisition from cache keys/source stamps |
| Sequence/navigation | Actual input plus work through real sequence hook and exclusions/failure setters | Healthy exact current stamp/paths and old failure text. Real optional catch remains, same owner refuses otherwise-successful input/result installation |
| Standalone LayoutInput | Actual doc, both notes, current headers/footers/story_bodies, explicit detached owner where applicable | One for_layout acquisition before preparation, not per Field. Current pure scalar styles/font/media do not change B. Repeated prepared Cow/output contributes0 |
| Layout private note None route | stored_note_cache_runs via append_cached_note_contents with optional input=None | Mandatory work remains present, actual projection charged to parent. Missing source/paint context cannot renew/erase account |
| Engine old failure | Actual existing view/model/namespace/late note-convergence cause after optional Body work | Exact actual old Result wins, no success finalizer replaces it. Existing cleanup remains. Swallowed new refusal with otherwise old-success refuses cache/media/result publication |
| Native glossary | Current typed glossary with separate raw/context/Math/shared alternatives | Exact with/without independently summed B difference, source-owned current record mutation/deletion changes actual contribution. Same staging parent visits real glossary Fields |
| HTML document/fragment | Actual HtmlInput.document root, one output-local String | Healthy bytes/marks/links exact. One owner through prepare and prepared projection/recursive children. New failure returns whole empty, no scaffold/prefix or scalar success |
| Markdown | Same original HtmlInput root through collect recursion | Healthy literal whitespace/specials/links exact. Owner reaches actual1176 projection and prepared paragraph recursion. New refusal gives whole empty |
| Native update then save | Existing public sequence with one parent through both real acceptors | Earlier update commit remains on later old save Err. New refusal gates the actual next installation, no fictitious private/global rollback |

## Literal/currentness protocol

Use original parser-created ordered fixture from FIXTURE-CONTROLS6, including actual child, source and owner assertions. Retain the actual simple/complex/ordered distinction. Observe old direct healthy values and actual callable errors independently before implementation. The child override `after` and outer override `Z` remain their distinct source-fixed tests. Do not edit private ordered_result to force a carrier.

For the additional Body-reentry literal, embed the complete frozen DrawingML anchor T fixture in an actual retained SDT wrapper inside that parser-created ordered Field. Assert actual ordered owner and actual reached run-wrapper/TextBox dispatch BEFORE claiming accounting coverage. Its T raw37/new namespace71/closed108 remains a physical primitive vector, not the operation total. Old constructor/setup failure stops the row. The BAD B sibling literal reaches its independently frozen page-size integer cause when the earlier path is healthy. An early old malformed marker/root/namespace competitor still wins at its real reached location.

Use the shared-source amplification plan in LITERALS7 as a proposed DEFAULT-limit refusal discriminator only after independently measuring all actual held owner/storage slots from the literal graph. Fixed8192 actual Field clones are fixed input, not a retry loop. Source/ordered paragraph/normalized blob shared identities must actually agree, and owned copied raw/context slots must still be counted. If default demand does not exceed actual bound or real setup fails, preserve that observation and return the control to design disposition. Do not lower a public limit, change the count or call setup101 a semantic kill. This protocol does not claim that default-budget refusal has already been proved or that all entry paths have the same work frontier.

Dedicated lower cfg(test) limit/poison controls remain lower mechanical sensitivities. State is private in dependency builds, so external HTML/layout tests may NOT assume access to a lower cfg(test) setter or poison hook. No new feature/public test constructor is added. Cross-crate healthy identity/call-site tests use ordinary interfaces. Cross-crate new refusal uses a genuinely qualified real default-limit input, and poison mechanics stay at the actual lower owning module. Distinguish these controls in evidence.

The whole-string empty compatibility tests independently retain the original actual full healthy HTML/Markdown values and a later actual scalar/table suffix. A failure during a nested prepared Field must not return the earlier accumulated output or append that suffix as a partial success. Ordinary healthy-Body old preparation None still follows its established fallback. Result/counter observation comes from the actual parent state and actual copy/install sites, never error text or candidate output.

## Sensitivities and restoration

Isolate: drop only glossary from factory input, call one public Field facade inside engine, lose work only on the None-input note route, finalize/drop after HTML preparation, omit only Markdown projection work, renew at generated reopen, replace the inherited MODEL limit during Scoped registration, publish pending caches before Body gate, or ignore final refusal in document/fragment/Markdown. Each must be killed by its specific independent creator/consumer/currentness/acceptance assertion. Mutation/source/known restoration and compiler/runtime authority remain separate Root grants. No test expectation changes to manufacture a kill.

Preserve every original literal, current/local/future acceptance and final rider. Actual frozen source/API/consumer preflight, original semantic OLD, independent fixed GREEN, real default and mechanical distinctions, restored sensitivities, changed-crate strict/scoped checks and full different implementation microscope remain unearned. END.


## Operative complete design selection and historical-stage reconciliation

This section is the current complete design contract selected by the INT under the standing understanding ruling, using independent full contract pass4 plus affected pass5. It changes no product behavior by itself. Root's eventual first Status line approved means DESIGN APPROVAL ONLY with zero remaining contract findings in those assessments. It does not mean implementation, compiled API availability, semantic test success, full LOCAL, provider completion, integration or final acceptance. Root alone applies the owned status metadata after the separate F378 clean integration boundary and actual policy check. Until that action the real canonical plan remains draft.

The complete reviewed image6 above is preserved byte-for-byte before this section. Its sole original canonical prefix and every historical Q disposition remain intact. This reconciliation selects the already independently assessed combined mechanism, API8 and forests/table amendments. It does not change its numeric/error/source/compatibility choices or claim another independent review. All current material contracts are embedded below in this SAME canonical-plan candidate. No temporary directory, scratch packet, private worktree or external author file is required as an operative signature, fixture, selector, creator/acceptor or remaining-duty authority. Earlier such paths retain provenance/evidence attribution only. Actual repository source and normative canonical plans remain primary sources, not generated APIs.

### Explicit precedence over proposal-stage statements

| Earlier wording or contract stage retained above | Current operative meaning |
|---|---|
| Status draft, Draft is not approval-ready, Q460/Q493/Q504 BLOCKS/BLOCKING approval and still-unclosed caller statements | Historical stage at that passage's recorded epoch. Full pass4 closed prior D3/D4/D5, affected pass5 closed D6/Q1354 with0D0S0N. Those are no longer unresolved DESIGN findings. Every associated actual source/LOCAL/final obligation remains unearned |
| NONAUTHORITATIVE, proposed, unimplemented, not currently callable, different pass4/pass5 required | Historical authorship/approval status. The INT selects these mechanisms as the design after the actual reviews. Unimplemented/not callable remains factually true of current product until source is written and compiled. No further unchanged confirmation review is invented |
| No public API beyond Body field, private-only/no-public-context bridge assertions | Earlier superseded mechanism choices. The exact public Rust interfaces and compatibility below are operative, including opaque work, contextual reader/writer/Field/Revision/layout/navigation interfaces and the numeric-parent template constructor |
| Earlier four-operand Body root_start or six-operand for_layout without detached Table | Superseded shapes. The latest reviewed prepared RootAttributePlan/root_start and BodyPublicationContext/PropertyReplayContext clauses control the private Body writer. The seven-operand for_layout definition below includes actual Option<&CT_Tbl> |
| Earlier borrowed-only work view, old normalized allowance/refused reuse or immediate-propagation choices | Historical rejected alternatives. Operative work owns/borrows/retains the separate Body mutex, MODEL uses actual held storage and optional old fallback/actual old escaping Result priority remains. No old checker input changes |
| Earlier narrow nine/fourteen-file work list or table test-literal-only/no layout product statement | Superseded by fifteen existing lower files and the actual Native/layout/table/HTML/Markdown transport/acceptance work list below. No unrelated layout algorithm, new module or dependency edge is added |
| No new public Source API | Remains a prohibition on new Source production/registration/permission primitives. Public numeric-context APIs and the existing-constructor overload are explicit additions with unchanged genuine Source admission. A work handle creates no Source/map/role/lineage authority |
| Old narrower implicit parsed/assigned None selector | Rejected. All current None values have one uniform legacy policy, without assignment history. Some/current replacement/deletion and complete child captures are the selected observable distinctions |
| Earlier canonical/scratch hash, old failure, survivor or unvisited tail | Remains evidence only of its exact original epoch. Design approval does not relabel it, repair a failed outcome, qualify unvisited tails or produce provider readiness |

Repeated old signatures are historical where this table identifies their replacement. Use the exact current public interface section and selected latest private prepared-plan/context blocks, not an older shorter list. API8's embedded inventory is a mechanically checked index of those same choices. Any newly discovered incompatible real caller after the actual Base changes requires normal explicit reconciliation before source adoption, never an invented API or error suppression.

### Current storage, source domains, budgets and acceptance

The new CT_Body root_attributes is the existing opaque internal attribute-record representation, not a transcript or Source token. Genuine main Body Start/Empty captures its own current root metadata including declaration-only presence, with mandatory qualified attribute interpretation and exact preallocation record admission. New/default/root-unavailable and docPartBody/txbxContent wrappers keep None. Current Some is meaningful even when redundant. Replacement/deletion/current equality/Clone/frame/cache/swap/rollback all include the actual field. The Rust exhaustive-literal/pattern source break is intentional and must be migrated/documented, with SemVer/F321/installed union debt retained.

Every current None uses the same existing legacy wrapper behavior. Some supplies only its actual current main Body input declarations. Complete real child captures keep their own input scope regardless of parent None/Some. Original input interpretation and actual destination naming remain distinct through every typed/raw/property/table/control/Field/revision/section publisher. Generated Word names are destination-owned. Main Body attributes never migrate to docPartBody or txbxContent. No historical document bytes, equal byte/text match, output map or namespace spelling supplies source ownership.

Keep MODEL N <= checked K*B_model, K=W_NS.len()+64=124. B_model counts actual held raw XML and stored namespace-context slots once per real owner/member, including actual current glossary and detached Table where selected. Scalars, generated/prepared/reparsed output, old normalization allowances/counters and Source/map receipts supply0. Genuine initial XML and independent Scoped roots retain their separately selected producer baseline/limits. The Owned MODEL-to-inherited-Scoped move preserves its actual capacity/spent/refused/poison and cannot gain Body capacity from later Source registration. Source registration still performs its original independent checks.

The separate Body state never alters NormalizedOutputWork or the old Field sink. Real optional catches stay where they are. A genuinely reached old escaping Result retains its actual cause. Subsequent selected outputs, even zero-insertion, and otherwise-successful real publication/mutation/root acceptance check the same sticky owner. No poison reset, trusted poisoned counters, implicit TLS parent, quota increase, generated Original enrollment or new Source authority is selected. Declared record50/38/36, namespace27/25/52 and old output44/69 are distinct actual units. Raw22 plus stored namespace12 gives B34/limit4216 only for the specified new-model Table control, never a substitute for a parsed retained-owner ledger.

Actual current field/property/control/revision/package updates retain existing old validation order and honest partial effects. Unit refresh gates its coupled cache assignments on Some and new failure gives no update. Independent None still finalizes, inherited None remains local. Public Field views' dedicated failure is whole empty. Public HTML/Markdown own the original input until whole-string acceptance and return whole empty on new failure, including no document scaffold or partial prefix. Old healthy-Body ordinary fallback remains distinct. Public detached table layout owns actual input plus borrowed CT_Tbl once and gates final TableBlock, without a cloned BodyContent or per-cell/trial roots. Existing font/numbering/diagnostic/callback side effects are not globally rolled back.

### Authoritative public Rust interface definitions

These are design signatures with implementation bodies omitted. They add no callable to current source by themselves. Within the lower block Result is rdocx_oxml::Result. Existing ordinary signatures remain unless the current Body public field is explicitly added. All numeric handles are opaque. Names in this block control over historical shorter or private-only statements.

```rust
pub struct CT_Body {
    pub content: Vec<std::sync::Arc<BodyContent>>,
    pub sect_pr: Option<CT_SectPr>,
    #[doc(hidden)]
    pub root_attributes: Option<Vec<u8>>,
}

pub struct ParseCaptureWork<'a> { owner: ParseCaptureOwner<'a> }
// Private representation, not publicly constructible or inspectable.
enum ParseCaptureOwner<'a> {
    Owned(std::sync::Mutex<ParseCaptureState>),
    Borrowed(&'a std::sync::Mutex<ParseCaptureState>),
    Scoped(std::sync::Arc<WordOperationIdentity>),
}
impl ParseCaptureWork<'static> {
    pub fn for_field(field: &Field) -> Result<Self>;
    pub fn for_document(
        document: &CT_Document,
        footnotes: Option<&CT_Footnotes>,
        comments: Option<&CT_Comments>,
        glossary: Option<&CT_GlossaryDocument>,
        story_parts: &[&std::sync::Arc<Vec<u8>>],
    ) -> Result<Self>;
    pub fn for_layout(
        document: &CT_Document,
        notes: [Option<&CT_Footnotes>; 2],
        headers_footers: &[&CT_HdrFtr],
        story_bodies: &[&CT_Body],
        detached_paragraph: Option<&CT_P>,
        detached_content: Option<&BodyContent>,
        detached_table: Option<&CT_Tbl>,
    ) -> Result<Self>;
}
impl ParseCaptureWork<'_> {
    pub fn finish(&self) -> Result<()>;
}
pub struct TemplateBodyInput<'a> {
    pub data: &'a serde_json::Value,
    pub work: ParseCaptureWork<'static>,
}
impl<'a> ScopedWordOperation<'a> {
    pub fn body_capture_work(&self) -> ParseCaptureWork<'static>;
    pub fn with_template_word_inputs_with_body_work(
        original_parts: Vec<(&'a str, &'a [u8])>,
        current_paragraphs: Vec<&'a CT_P>,
        current_bodies: Vec<&'a CT_Body>,
        current_texts: Vec<&'a CT_Text>,
        current_fields: Vec<&'a Field>,
        current_word_sources: Vec<&'a [u8]>,
        template: TemplateBodyInput<'a>,
    ) -> Result<Self>;
}
impl Field {
    pub fn cached_display_field_segments_with_body_work<'s>(
        &'s self, work: &ParseCaptureWork<'_>,
    ) -> Result<Vec<(&'s str, Option<&'s CT_RPr>, &'s Field)>>;
    pub fn refresh_cached_field_projection_with_body_work(
        &mut self, work: &ParseCaptureWork<'_>,
    ) -> Result<()>;
    pub fn normalize_cached_result_owner_with_body_work(
        &mut self, work: &ParseCaptureWork<'_>,
    ) -> Result<()>;
    pub fn cached_result_owner_projection_with_body_work(
        &self, work: &ParseCaptureWork<'_>,
    ) -> Result<Option<CT_P>>;
    pub fn validate_for_attachment_with_body_work(
        &self, work: &ParseCaptureWork<'_>,
    ) -> Result<()>;
    pub fn source_replacement_with_body_work(
        &self, work: &ParseCaptureWork<'_>,
    ) -> Result<Option<(&[u8], Vec<u8>)>>;
    pub fn set_cached_runs_with_comment_ranges_with_body_work(
        &mut self, runs: Vec<CT_R>, ranges: Vec<CommentRangeMarker>,
        work: &ParseCaptureWork<'_>,
    ) -> Result<()>;
}
impl CT_Revision {
    pub fn physical_content_paragraph_mut_with_body_work(
        &mut self, work: &ParseCaptureWork<'_>,
    ) -> Result<Option<&mut CT_P>>;
}
```

The CT_Body block above denotes the field inventory only. Retain existing derives, actual debug/release Clone implementation, type attributes and current visibility of content/sect_pr. The shown doc(hidden) belongs only to the new field. This is a Rust exhaustive-literal/pattern source break despite field hiding. Default/new/root-unavailable and docPartBody/txbxContent stay None. Genuine current main Body Some, including declaration-only presence, propagates through current equality/Clone/frame/cache/swap/rollback. No new binding field is exposed.

The following concrete lower reader/writer extensions have the same Result/error alias and mandatory work borrow. Their substantive core preserves the corresponding old parser or writer and actual Reader/Writer/map/provenance behavior. They do not acquire/finalize another root:

```rust
impl CT_Document {
    pub fn from_xml_with_body_work(
        xml: &[u8], work: &ParseCaptureWork<'_>,
    ) -> Result<Self>;
}
```

```rust
impl CT_Comments {
    pub fn from_xml_with_body_work(
        xml: &[u8], work: &ParseCaptureWork<'_>,
    ) -> Result<Self>;
}
```

```rust
impl CT_Footnotes {
    pub fn from_xml_with_body_work(
        xml: &[u8], work: &ParseCaptureWork<'_>,
    ) -> Result<Self>;
}
```

```rust
impl CT_HdrFtr {
    pub fn from_xml_with_body_work(
        xml: &[u8], work: &ParseCaptureWork<'_>,
    ) -> Result<Self>;
}
```

```rust
impl CT_GlossaryDocument {
    pub fn from_xml_with_body_work(
        xml: &[u8], work: &ParseCaptureWork<'_>,
    ) -> Result<Self>;
}
```

```rust
impl CT_P {
    pub fn from_xml_fragment_with_body_work(
        xml: &[u8], work: &ParseCaptureWork<'_>,
    ) -> Result<Self>;
    pub fn from_xml_fragment_checked_with_body_work(
        xml: &[u8], work: &ParseCaptureWork<'_>,
    ) -> Result<Self>;
    pub fn from_xml_after_start_with_body_work(
        reader: &mut quick_xml::Reader<&[u8]>, work: &ParseCaptureWork<'_>,
    ) -> Result<Self>;
    pub fn to_xml_with_body_work<W: std::io::Write>(
        &self, writer: &mut quick_xml::Writer<W>, work: &ParseCaptureWork<'_>,
    ) -> Result<()>;
}
```

```rust
impl CT_Document {
    pub fn to_xml_with_body_work(
        &self, work: &ParseCaptureWork<'_>,
    ) -> Result<Vec<u8>>;
}
```

```rust
impl CT_Comments {
    pub fn to_xml_with_body_work(
        &self, work: &ParseCaptureWork<'_>,
    ) -> Result<Vec<u8>>;
}
```

```rust
impl CT_GlossaryDocument {
    pub fn to_xml_with_body_work(
        &self, work: &ParseCaptureWork<'_>,
    ) -> Result<Vec<u8>>;
}
```

```rust
impl CT_Footnotes {
    pub fn to_xml_footnotes_with_body_work(
        &self, work: &ParseCaptureWork<'_>,
    ) -> Result<Vec<u8>>;
    pub fn to_xml_endnotes_with_body_work(
        &self, work: &ParseCaptureWork<'_>,
    ) -> Result<Vec<u8>>;
}
```

```rust
impl CT_HdrFtr {
    pub fn to_xml_header_with_body_work(
        &self, work: &ParseCaptureWork<'_>,
    ) -> Result<Vec<u8>>;
    pub fn to_xml_footer_with_body_work(
        &self, work: &ParseCaptureWork<'_>,
    ) -> Result<Vec<u8>>;
}
```

The existing CT_P Writer generic already has concrete Vec and tracked Word-output consumers. No new generic family or trait is selected. Paragraph-after-start consumes the actual already reached Reader state. Neither reader nor writer context supplies Source membership or a map.

Within the following layout block Result is oxml_layout::Result and the existing layout types retain their modules. The inherited hooks never acquire another owner:

```rust
pub fn layout_document_with_reusable_engine_with_body_work(
    engine: &mut engine::Engine, input: &LayoutInput, work: &ParseCaptureWork<'_>,
) -> Result<WordLayoutResult>;
pub fn measure_content_deterministic_with_body_work(
    input: &LayoutInput, content: &std::sync::Arc<BodyContent>,
    available_width: f64, related_story_scope: Option<&str>,
    work: &ParseCaptureWork<'_>,
) -> Result<(f64, Vec<Diagnostic>)>;
// Defined in the existing engine module.
pub fn evaluate_sequence_fields_with_body_work(
    input: &LayoutInput, work: &ParseCaptureWork<'_>,
) -> Result<WordSequenceSnapshot>;
impl WordSequenceSnapshot {
    pub fn set_navigation_exclusions_with_body_work(
        &mut self, input: &LayoutInput,
        exclusions: Vec<(WordSourcePath, Vec<usize>)>,
        work: &ParseCaptureWork<'_>,
    ) -> Result<()>;
    pub fn set_navigation_failure_with_body_work(
        &mut self, input: &LayoutInput, message: String,
        work: &ParseCaptureWork<'_>,
    ) -> Result<()>;
}
// Existing public table signature, unchanged, in the existing table module.
pub fn layout_table(
    tbl: &CT_Tbl, available_width: f64, styles: &CT_Styles,
    input: &LayoutInput, media: &MediaRegistry, fm: &mut FontManager,
    num_state: &mut NumberingState, diagnostics: &mut Vec<Diagnostic>,
    doc_grid: Option<&CT_DocGrid>,
) -> Result<TableBlock>;
```

Existing public render signatures remain String-returning to_html_document, to_html_document_with_charts, to_html_fragment, to_html_fragment_with_charts, to_markdown and to_markdown_with_charts, with their current HtmlInput/HtmlOptions/chart operands. New dedicated acquisition/refusal/poison yields whole empty String, including document conversion, never a partial prefix or empty scaffold. Ordinary healthy-Body old fallback remains. Existing nonfallible Field views yield whole empty only at their selected dedicated new failure frontier. Existing public unit refresh gives no coupled cache update at its dedicated failure frontier. Native public signatures, HtmlInput, LayoutInput and Python argument/default/method surfaces remain unchanged.

### Actual implementation file and HLD work list

The registered story remains S96.1, size M, regression gate, depending only on actual completed F329/F331/F372. No new source file, crate, module, trait, feature or type-generic family is selected. Existing Writer generic use has actual Vec and tracked Word-output consumers. The explicit current product/test scope is:

| Existing files | Current selected work |
|---|---|
| crates/rdocx-oxml/src/document.rs, text.rs, drawing.rs, revision.rs, content_control.rs, table.rs, comments.rs, footnotes.rs, header_footer.rs, placeholder.rs, glossary.rs, properties.rs, paragraph_properties.rs, run_properties.rs, math.rs | The complete15-file lower union: current Body storage/read/write/Clone/Eq, explicit original/destination private contexts and raw/map bridge, same-parent reader/writer/Field/Revision/Scoped interfaces, fallible held storage including all13 Math variants and private Preservation |
| crates/rdocx/src/document.rs, field.rs, template.rs | Actual validator creator/continuation, Native forest/glossary, template numeric-parent handoff/replay geometry/retained contribution, current Field/REF/TOC/generated tables, layout/staging/save/reopen and real receiver/package/cache/output acceptors |
| crates/rdocx/src/comparison.rs | Current Body synthetic construction migration and preserved comparison ownership/equality only, no unrelated mechanism redesign |
| crates/rdocx-layout/src/lib.rs, engine.rs, table.rs | Actual whole-layout/sequence/navigation/measurement/paragraph/Table roots and inherited contexts, source registry/semantic Revision/ordinary and stored Fields, trials/nested tables, current cache/media/result gating. input.rs is a read/applicability source with no new persistent field/lifetime |
| crates/rdocx-html/src/lib.rs, emitter.rs, markdown.rs | Outer conversion ownership, actual preparation and recursively prepared projection, same-parent optional fallback and whole output acceptance. HtmlInput/public existing signatures stay |
| crates/rdocx/tests/regression_test.rs, integration_test.rs and existing tests in the named lower/Native/layout/HTML files | Exact current construction/pattern migration and discriminators under existing carriers. No new test file/module/binary. All21 F405 selectors/four configs below remain exact, with additional affected existing layout/HTML carriers |
| docs/hld/03-architecture.md, 04-opc-and-packaging.md, 10-bindings-spec.md, 12-testing-strategy.md, 14-development-backlog.md | Actual owner/source/API/current Body/error/work/compatibility/local and final gate intent, all required before implementation verification. No changelog or unearned future completion |

The original exhaustive CT_Body construction/pattern/frame/swap inventory above stays mandatory and must be rechecked at actual worker Base. New actual callers are not silently excluded because old source line numbers changed. Existing source maps/provenance/currentness and physical schema order retain their own checks.

### Design validation checklist, completed as author reconciliation

This table records normal approval-readiness authoring, not an independent review or runtime qualification. Independent authority is only the actual full pass4 and affected pass5 cited below.

| Canonical /design check | Concrete design selection/evidence | Implementation or final duty still due |
|---|---|---|
| Story metadata/spec and formal dependency status | Registered F405 size M/regression/F329,F331,F372, actual canonical spec clauses retained. Current BACKLOG/CURRENT done, Root state completed and actual integration/LOCAL ancestors recorded below | Root recheck actual apply/claim policy and Base, no new completion |
| Public contract, compatibility and lifetimes | Complete exact public Rust definitions, API8, whole-empty/no-update frontiers, actual typed Body field break and unchanged Python/Native surface. Owned versus borrowed/scoped return lifetimes and real partial effects explicit | Source/API/docs/installed/WASM/SemVer/F321 and actual call qualification |
| Numeric behavior | Exact held-slot K124 domain, independent initial/Scoped domains, checked sums, repeated/failed physical work, separate record/namespace/output examples and zero/refusal/poison policy | Actual primitive/copy/loop/factory/finalizer observations and real bound controls. No new user-facing numeric unit/rounding/boolean conversion is introduced |
| XML placement and operations | Main Body versus docPartBody/textbox authority, generated exact-zero/gap versus real Items/sections, ordered child/control/table/paragraph boundaries and qualified source/destination declarations. Copy/clone/repeat/splice/replace/delete/unwrap/marker/currentness obligations retained under their actual A/T criteria | Real valid/invalid placement, opaque/namespace/presence/currentness and actual save/reopen/schema/Word controls |
| Raw XML checks and first errors | Selected actual reader/attribute-expanded-name policy, old lexical/namespace/iterator/pool/arithmetic/resource order, exact new-value deferral only where selected, six root/Body error rows and real later competitors | Independent old callable baselines and reached actual causes, no event-parser-as-schema claim or error-text classifier |
| Whole A-ID/consumer/evidence map | Every A1-A12/T1-T12 and original F352/future composed contract retained, actual Native/lower/layout/Table/HTML/Markdown/glossary publishers and acceptors embedded | All current LOCAL, held/fresh/edit/assign/clear/callback/reopen composition, no missing native case reduced away |
| Qualification/risk | Regression is the sole story gate. Actual artifact/catalogue/first-frontier rules and21 selectors/four configurations embedded. Default-limit8192 input is prospective with setup/bound proof, private lowered limit/poison remains mechanical | Genuine OLD/FIXED, restored sensitivities, scoped/strict/static/HLD/full implementation microscope, integration/provider ancestry and final riders |
| Contract closure1 operations/callables | Reviewed full image, full public definitions, latest private contexts, actual lexical/current Table inventory, factory/creator/acceptor and fallback/return/installation choices below | Exact source/caller migration and no fictional current API |
| Contract closure2 supported kinds/publishers | Main and wrapper bodies, typed/raw/control/revision/drawing/Field/Math/Table paths, late attempts and no-source/None/empty cases retain their finite substantive dispatch | Positive aliases/parents and strict negative/inverse/error controls |
| Contract closure3 repeated signatures/bindings | This operative public section and API8 control historical private-only/shorter forms. Seven-operand for_layout and real Table route replace the only remaining D6 shape. Existing Python API unchanged | Binding compile/install/release union rather than invented Python methods |
| Contract closure4 imported variants and current values | Actual Some/None/replacement/deletion and child-complete captures, current cache overrides/ordered/simple/complex source alternatives, standalone versus inherited behavior explicit | Held/fresh/current assignment/clearing/reopen and exact old-source applicability |
| Contract closure5 current source and history | Preapproval source/authority snapshot, current Root HEAD, complete review hashes and dependency ancestors embedded. No worker owns F405 yet. Historical failures/survivors/private results retain their epochs | Actual worker acknowledges adopted plan/instruction revisions before source. Any F378 integration change gets an affected Base/caller rebind before Root action |
| Contract closure6 performance/work | Literal finite workload and deterministic N/record/slot/trial/copy metrics, actual allocation boundaries and artifact-bound future measurements are selected. No timing/RSS or native parity claimed from counters | Pin real timed workload/profile/sampling/threshold under the existing resource/RSS final rider before measurement, keep correctness and independent native/oracle gates |

No unanswered product question is submitted to the user. All design recommendations use the INT's adopted understanding ruling and reviewed choices. A discovered source incompatibility is a normal design/source gate, never permission to bypass a refusal or grant new Source/credit.

### Current risk routing and exact pending riders

Layout context/cache/acceptance changes require HLD08 and deterministic font baselines, including the actual deterministic detached-table constructor. Parser/serializer and raw/relocation changes require HLD04/06 qualified names, schema sequence, complete unmodelled custody and real roundtrips. Public Rust APIs/current field break require HLD10, SemVer/F321/three-host, installed and final publish-dry-run/.crate size applicability. Existing WASM/PyO3 compile coverage and full-test binding exclusions remain. Cached/empty/grammar/shared behavior requires actual held/fresh/edit/current/reopened same-input consumer controls and atomicity/partial-effect distinctions. External oracle/native claims require pinned real versions and independent artifacts. Completion/evidence metadata changes require actual Root policy checks, without rerunning unchanged product evidence. No new unit conversion, asset/licence/version script, trait/feature/crate or dependency edge is selected.

The final hash49 corpus is mandatory and immutable, with intentional nested-empty/Body metadata deltas separately labelled/reviewed if applicable. Deterministic fonts remain required, no worker rerecord. All installed/exact-package/native/Python/WASM/API/Word/schema/resource/RSS/SemVer/F321/full/release-facing riders remain pending at their original integrated boundary, never used to replace current LOCAL or to complete a provider from design approval.

### Local contract navigation

The complete creator/acceptor table is the section headed F405 proposal7 creator and acceptor controls above, with the operative Q1354 D6 bounded proposal8 Table continuation. The exact Native/lower/layout/HTML/Markdown transport table is F405 owned closure7 plus Q1354 detached Table continuation. Actual private root/Body merges and raw/source/map signatures are the latest prepared-plan and recursive publication sections above. Their full content is retained in this plan, not imported dynamically from a scratch path. The embedded API/forest/caller/literal/command data below supplies their complete external inventories.

Current obsolete stage-specific references such as HANDOVER4/5/6, SOURCE-BINDINGS5/6/7/8, API7 or a proposed packet path are provenance, not additional operative definitions. Use the embedded current signatures/data and actual repository source. The current source hashes below are a preapproval snapshot, not a self-referential required SHA of this newly approved plan or a promise that future worker Base never changes.

### Complete material API8 inventory

The following is embedded contract data. Paths inside it identify provenance or actual repository source, not a requirement to retain an author scratch artifact. The definitions and literal bytes are present here in full.

```json
{
  "authority": "proposed material API inventory only, unimplemented, no Source/map/role grant",
  "retained_from6": {
    "ParseCaptureWork": [
      "for_field(&Field) -> Result<ParseCaptureWork<static>>",
      "finish(&self) -> Result<()>"
    ],
    "Field": [
      "cached_display_field_segments_with_body_work",
      "refresh_cached_field_projection_with_body_work",
      "normalize_cached_result_owner_with_body_work",
      "cached_result_owner_projection_with_body_work",
      "validate_for_attachment_with_body_work",
      "source_replacement_with_body_work",
      "set_cached_runs_with_comment_ranges_with_body_work"
    ],
    "ScopedWordOperation": [
      "body_capture_work(&self) -> ParseCaptureWork<static>"
    ]
  },
  "amended_unimplemented_factory": {
    "ParseCaptureWork::for_document": "(document: &CT_Document, footnotes: Option<&CT_Footnotes>, comments: Option<&CT_Comments>, glossary: Option<&CT_GlossaryDocument>, story_parts: &[&Arc<Vec<u8>>]) -> Result<ParseCaptureWork<static>>"
  },
  "new_factories": {
    "ParseCaptureWork::for_layout": "(document: &CT_Document, notes: [Option<&CT_Footnotes>;2], headers_footers: &[&CT_HdrFtr], story_bodies: &[&CT_Body], detached_paragraph: Option<&CT_P>, detached_content: Option<&BodyContent>, detached_table: Option<&CT_Tbl>) -> Result<ParseCaptureWork<static>>"
  },
  "new_grouping": {
    "TemplateBodyInput<a>": "public data: &a serde_json::Value, public work: ParseCaptureWork<static>, no builder/reset/admission method"
  },
  "new_constructor_overload": {
    "ScopedWordOperation::with_template_word_inputs_with_body_work": "(original_parts: Vec<(&a str,&a [u8])>, current_paragraphs: Vec<&a CT_P>, current_bodies: Vec<&a CT_Body>, current_texts: Vec<&a CT_Text>, current_fields: Vec<&a Field>, current_word_sources: Vec<&a [u8]>, template: TemplateBodyInput<a>) -> Result<Self>"
  },
  "new_reader_endpoints": {
    "CT_Document::from_xml_with_body_work": "(xml: &[u8], work: &ParseCaptureWork) -> Result<Self>",
    "CT_Comments::from_xml_with_body_work": "(xml: &[u8], work: &ParseCaptureWork) -> Result<Self>",
    "CT_Footnotes::from_xml_with_body_work": "(xml: &[u8], work: &ParseCaptureWork) -> Result<Self>",
    "CT_HdrFtr::from_xml_with_body_work": "(xml: &[u8], work: &ParseCaptureWork) -> Result<Self>",
    "CT_GlossaryDocument::from_xml_with_body_work": "(xml: &[u8], work: &ParseCaptureWork) -> Result<Self>",
    "CT_P::from_xml_fragment_with_body_work": "(xml: &[u8], work: &ParseCaptureWork) -> Result<Self>",
    "CT_P::from_xml_fragment_checked_with_body_work": "(xml: &[u8], work: &ParseCaptureWork) -> Result<Self>",
    "CT_P::from_xml_after_start_with_body_work": "(reader: &mut quick_xml::Reader<&[u8]>, work: &ParseCaptureWork) -> Result<Self>, same already consumed Start and cursor"
  },
  "new_writer_endpoints": {
    "CT_Document::to_xml_with_body_work": "(&self, work: &ParseCaptureWork) -> Result<Vec<u8>>",
    "CT_Comments::to_xml_with_body_work": "(&self, work: &ParseCaptureWork) -> Result<Vec<u8>>",
    "CT_GlossaryDocument::to_xml_with_body_work": "(&self, work: &ParseCaptureWork) -> Result<Vec<u8>>",
    "CT_Footnotes::to_xml_footnotes_with_body_work": "(&self, work: &ParseCaptureWork) -> Result<Vec<u8>>",
    "CT_Footnotes::to_xml_endnotes_with_body_work": "(&self, work: &ParseCaptureWork) -> Result<Vec<u8>>",
    "CT_HdrFtr::to_xml_header_with_body_work": "(&self, work: &ParseCaptureWork) -> Result<Vec<u8>>",
    "CT_HdrFtr::to_xml_footer_with_body_work": "(&self, work: &ParseCaptureWork) -> Result<Vec<u8>>",
    "CT_P::to_xml_with_body_work<W:Write>": "(&self, writer: &mut quick_xml::Writer<W>, work: &ParseCaptureWork) -> Result<()>"
  },
  "new_revision_endpoint": {
    "CT_Revision::physical_content_paragraph_mut_with_body_work": "(&mut self, work: &ParseCaptureWork) -> Result<Option<&mut CT_P>>, return borrows only self"
  },
  "new_layout_hooks": {
    "layout_document_with_reusable_engine_with_body_work": "(engine: &mut Engine, input: &LayoutInput, work: &ParseCaptureWork) -> Result<WordLayoutResult>",
    "engine::evaluate_sequence_fields_with_body_work": "(input: &LayoutInput, work: &ParseCaptureWork) -> Result<WordSequenceSnapshot>",
    "measure_content_deterministic_with_body_work": "(input: &LayoutInput, content: &Arc<BodyContent>, available_width: f64, related_story_scope: Option<&str>, work: &ParseCaptureWork) -> Result<(f64,Vec<Diagnostic>)>",
    "WordSequenceSnapshot::set_navigation_exclusions_with_body_work": "(&mut self, input: &LayoutInput, exclusions: Vec<(WordSourcePath,Vec<usize>)>, work: &ParseCaptureWork) -> Result<()>",
    "WordSequenceSnapshot::set_navigation_failure_with_body_work": "(&mut self, input: &LayoutInput, message: String, work: &ParseCaptureWork) -> Result<()>"
  },
  "unchanged_public_storage": [
    "LayoutInput",
    "HtmlInput",
    "Engine operation lifetime",
    "Native public method signatures"
  ],
  "changed_compatibility": [
    "existing CT_Body root_attributes public Rust source break retained",
    "public nonfallible HTML document/fragment/Markdown return whole empty String on new acquisition or final Body failure",
    "original dedicated standalone Field view empty and unit no-update rules retained"
  ],
  "prohibited": [
    "new Source primitive/registration permission",
    "new public quota/reset/admission",
    "persistent account in LayoutInput/Engine/Field",
    "new generic/trait/feature/module/file"
  ],
  "generic_justification": "CT_P contextual writer uses existing W:Write, with current Vec and tracked Word-record writer consumers. No new generic parameter family."
}
```

### Complete held forest selection

The following is embedded contract data. Paths inside it identify provenance or actual repository source, not a requirement to retain an author scratch artifact. The definitions and literal bytes are present here in full.

```json
{
  "authority": "actual held operand families and prospective independent sums",
  "Native_FIELD": [
    "current CT_Document",
    "current typed CT_Footnotes",
    "current typed CT_Comments Some/None",
    "current typed CT_GlossaryDocument Some/None",
    "actual selected header/footer/footnotes/endnotes/comments OPC Arc slots from current field story consumer"
  ],
  "Native_STAGING": [
    "same current typed four families including all glossary current/original docParts",
    "actual current Word XML OPC slots selected by existing serialization/source readers, before copied Vec creation"
  ],
  "Native_TEMPLATE": [
    "same current typed four families",
    "actual held XML source-part Arc slots passed by existing template input constructor, excluding non-XML binary media",
    "MODEL input acquired before semantic validator, inherited unchanged by numeric-parent constructor overload"
  ],
  "Layout_STANDALONE": [
    "actual LayoutInput.document",
    "actual footnotes and endnotes",
    "actual headers and footers",
    "actual story_bodies values including current raw/context alternatives",
    "explicit actual detached paragraph/content for public standalone primitive when supplied",
    "explicit actual borrowed detached CT_Tbl for table::layout_table, None for other roots, same existing owner/slot ledger"
  ],
  "HTML_MARKDOWN": [
    "actual HtmlInput.document only",
    "styles/numbering/media/charts/scalar strings supply zero new Body capacity"
  ],
  "zero_credit": [
    "prepared Fields/CT_P",
    "cloned/reparsed LayoutInput",
    "generated serialized XML/wrappers",
    "normalized allowances/output counts",
    "map/Source names/history/relationship IDs"
  ],
  "glossary_literal": {
    "raw": "<x:a xmlns:x=\"urn:k\"/>",
    "raw_bytes": 22,
    "setup": "existing parsed real glossary/docPart, clear default sect_pr on both value counterparts, append one separately owned RawXml slot only to actual current Body, no source getter/serialization",
    "independent_increment": "B_with - B_without is exact raw_bytes when every other held storage slot is unchanged; K increment is124*raw_bytes",
    "other_cases": [
      "same shared FieldSource/ordered paragraph/blob repeated across current and original docPart paths counted once",
      "separate equal raw Vec slots count twice",
      "current Body replacement/deletion changes actual slots without historical package fallback",
      "nested real Math preservation/context raw slots included once"
    ]
  },
  "root_mode": "MODEL inherited by child Scoped does not receive Scoped Original registration capacity changes. True independent Scoped roots retain their genuine existing union policy."
}
```

### Complete actual Table creator/caller inventory

The following is embedded contract data. Paths inside it identify provenance or actual repository source, not a requirement to retain an author scratch artifact. The definitions and literal bytes are present here in full.

```json
{
  "authority": "actual current lexical Table callable sites, including declaration/test locations, with concrete production dispositions in proposal8",
  "sites": [
    {
      "path": "crates/rdocx-layout/src/table.rs",
      "line": 410,
      "source": "pub fn layout_table("
    },
    {
      "path": "crates/rdocx-layout/src/table.rs",
      "line": 421,
      "source": "layout_table_inner("
    },
    {
      "path": "crates/rdocx-layout/src/table.rs",
      "line": 439,
      "source": "pub(crate) fn layout_table_with_provenance("
    },
    {
      "path": "crates/rdocx-layout/src/table.rs",
      "line": 453,
      "source": "layout_table_inner("
    },
    {
      "path": "crates/rdocx-layout/src/table.rs",
      "line": 471,
      "source": "fn layout_table_inner("
    },
    {
      "path": "crates/rdocx-layout/src/table.rs",
      "line": 755,
      "source": "layout_cell_content("
    },
    {
      "path": "crates/rdocx-layout/src/table.rs",
      "line": 1511,
      "source": "let (blocks, _) = layout_cell_content("
    },
    {
      "path": "crates/rdocx-layout/src/table.rs",
      "line": 1710,
      "source": "fn layout_cell_content("
    },
    {
      "path": "crates/rdocx-layout/src/table.rs",
      "line": 1776,
      "source": "let (nested, nested_semantics) = layout_table_inner("
    },
    {
      "path": "crates/rdocx-layout/src/table.rs",
      "line": 1913,
      "source": "let (nested, nested_semantics) = layout_table_inner("
    },
    {
      "path": "crates/rdocx-layout/src/table.rs",
      "line": 2459,
      "source": "layout_table("
    },
    {
      "path": "crates/rdocx-layout/src/table.rs",
      "line": 2733,
      "source": "let result = layout_table("
    },
    {
      "path": "crates/rdocx-layout/src/engine.rs",
      "line": 4876,
      "source": "BodyContent::Table(table) => crate::table::layout_table("
    },
    {
      "path": "crates/rdocx-layout/src/engine.rs",
      "line": 7299,
      "source": "return table::layout_table_with_provenance("
    },
    {
      "path": "crates/rdocx-layout/src/engine.rs",
      "line": 7356,
      "source": "let block_result = table::layout_table_with_provenance("
    },
    {
      "path": "crates/rdocx-layout/src/engine.rs",
      "line": 15869,
      "source": "table::layout_table_with_provenance("
    },
    {
      "path": "crates/rdocx-layout/src/engine.rs",
      "line": 16954,
      "source": "let (table, semantics) = table::layout_table_with_provenance("
    }
  ],
  "production_public_call_to_migrate": {
    "path": "crates/rdocx-layout/src/engine.rs",
    "line": 4876,
    "selected": "existing layout_table_with_provenance, same inherited context, sources=None, Document, empty path, top_level=true, select .0"
  },
  "existing_provenance_engine_calls": [
    7299,
    7356,
    15869,
    16954
  ],
  "local_nested_calls": [
    1776,
    1913
  ],
  "standalone_test_calls": [
    2459,
    2733
  ],
  "cell_final_and_intrinsic_calls": [
    755,
    1511
  ],
  "no_product_execution": true
}
```

### Complete detached Table literals and acceptance controls

The following is embedded contract data. Paths inside it identify provenance or actual repository source, not a requirement to retain an author scratch artifact. The definitions and literal bytes are present here in full.

```json
{
  "authority": "prospective literal/setup/independent-storage protocol, UNCOMPILED/UNRUN",
  "table_xml": "<w:tbl xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:x=\"urn:F405:table\"><w:tblPr><w:tblLayout w:type=\"fixed\"/></w:tblPr><w:tblGrid><w:gridCol w:w=\"4680\"/></w:tblGrid><w:tr><w:tc><w:tcPr/><w:p><w:fldSimple w:instr=\" OUTER \"><w:r><w:t>before</w:t></w:r><w:ins w:id=\"7\" w:author=\"producer\"><w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText> INNER </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r><w:r><w:t>inside</w:t></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r></w:ins></w:fldSimple></w:p></w:tc></w:tr><x:keep x:value=\"literal&amp;table\"/></w:tbl>",
  "table_xml_sha256": "5fe78c9dc70e5f3c4246f13417b108db869b2ee3a2b32602e10add7ec9a11f0c",
  "table_reentry_xml": "<w:tbl xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:x=\"urn:F405:table\"><w:tblPr><w:tblLayout w:type=\"fixed\"/></w:tblPr><w:tblGrid><w:gridCol w:w=\"4680\"/></w:tblGrid><w:tr><w:tc><w:tcPr/><w:p><w:fldSimple w:instr=\" OUTER \"><w:r><w:t>before</w:t></w:r><w:ins w:id=\"7\" w:author=\"producer\"><w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText> INNER </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r><w:sdt><w:sdtPr/><w:sdtContent><w:p><w:r><w:drawing xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:wp=\"http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing\" xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" xmlns:wps=\"http://schemas.microsoft.com/office/word/2010/wordprocessingShape\"><wp:anchor><wp:extent cx=\"10\" cy=\"20\"/><wp:docPr id=\"9\"/><wps:wsp><wps:spPr><a:prstGeom prst=\"rect\"/></wps:spPr><wps:txbx><w:txbxContent><w:p/></w:txbxContent></wps:txbx></wps:wsp></wp:anchor></w:drawing></w:r></w:p></w:sdtContent></w:sdt><w:r><w:t>inside</w:t></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r></w:ins></w:fldSimple></w:p></w:tc></w:tr><x:keep x:value=\"literal&amp;table\"/></w:tbl>",
  "table_reentry_xml_sha256": "01915a6062cf43190d06c520b0ae11834f2843a17ff2c3244aad558aea8395eb",
  "parser": "actual CT_Tbl::from_xml_fragment_checked at table.rs4531",
  "actual_input": "existing layout_with_styles empty body content, sect_pr=None, new root_attributes=None migration, no headers/footers/note/story bodies",
  "font_mode": "actual FontManager::new_deterministic(), no system font baseline",
  "width_points": 234.0,
  "healthy_expected_stored_text": "beforeinside",
  "healthy_shape": "one row, one cell, actual ordered Field paragraph. Existing fixed grid/layout semantics, actual text/paint/order and independent OLD geometry baseline, not merely is_ok or positive dimensions",
  "factory_operands": [
    "&input.document",
    "[input.footnotes.as_ref(), input.endnotes.as_ref()]",
    "actual borrowed headers and footers",
    "actual borrowed story_bodies",
    "None detached paragraph",
    "None detached content",
    "Some(actual original &CT_Tbl)"
  ],
  "new_model_exact_storage": {
    "base": "new concrete table with one plain scalar paragraph, all other raw/context slots explicitly empty, actual empty LayoutInput",
    "raw_slot": "CT_Tbl.extra_xml member at insertion0",
    "raw": "<x:a xmlns:x=\"urn:k\"/>",
    "raw_bytes": 22,
    "context_slot": "actual first plain Run.properties.language_extra_attributes",
    "context_pair": [
      "xmlns:x",
      "urn:k"
    ],
    "stored_namespace_bytes": 12,
    "B_model": 34,
    "K": 124,
    "capture_limit": 4216,
    "measurement_policy": "raw length and exact stored xmlns name/value lengths before semantic interpretation, no serializer/counter/output reference"
  },
  "parsed_ordered_storage": "B is independently enumerated actual table,row,cell,property,paragraph,Field/source/context/shared-blob storage before factory using retained finite classification. Do not transplant34 from the authored slot control. Addition/deletion of controlled raw22/context12 slot preserves all other captured alternatives for exact deltas.",
  "dedup_partners": [
    "same actual Table borrowed from existing input BodyContent::Table with detached Some, equal forest-only B/owner/slot visits",
    "same actual owner also reachable through actual enclosing BodyContent, no second Table invoice",
    "separate equal table has separate owned raw/context slots while actual FieldSource/ordered-paragraph/blob shared allocations remain deduplicated"
  ],
  "lifetimes": [
    "factory returns numeric static state after all acquisition borrows/frontier drop",
    "normal core takes immutable original table and local LayoutReadContext until return, no persistent model/account reference",
    "mutate/drop original after acquisition lexical scope and retain numeric state, output TableBlock owns values, no work lifetime in result"
  ],
  "refusal": {
    "fixed_shared_clones": 8192,
    "placement": "proposal7 unchanged shared-source reentry control in actual detached current cell under empty input",
    "preconditions": [
      "genuine parser/ordered Field/source setup",
      "actual raw/context/shared-slot independent B",
      "actual selected text-box dispatch and physical invoices",
      "default demand actually exceeds fixed actual bound"
    ],
    "stop": "any setup/default-bound failure is unqualified. Do not change count/literal or borrow unrelated input. Lower private limit/poison controls remain separate owning-module mechanics, unavailable cross-crate."
  },
  "trial_partner": "same original table except actual fixed->autofit property choice, count real rotated one-trial or ordinary min/max and final calls at actual sites on same work. Preserve existing declared-grid shortcut and old Results.",
  "old_error_policy": "actual escaping old LayoutError/cause wins, caught optional Body refusal stays sticky and otherwise-successful TableBlock refuses, no fake empty block or global FontManager/NumberingState/diagnostics rollback",
  "all_runtime_results": "unvisited by this authoring"
}
```

### Complete retained Field/channel and rendering literal protocol

The following is embedded contract data. Paths inside it identify provenance or actual repository source, not a requirement to retain an author scratch artifact. The definitions and literal bytes are present here in full.

```json
{
  "authority": "fixed prospective operands only, no observation of new code",
  "inherited_ordered_fixture": {
    "role": "prospective literal protocol, uncompiled/unrun",
    "original_ordered_fixture": {
      "source": "crates/rdocx-oxml/src/text.rs:53148 normalization_affine_summary_matches_current_model_and_shared_occurrences",
      "xml_children": "<w:fldSimple w:instr=\" OUTER \"><w:r><w:t>before</w:t></w:r><w:ins w:id=\"7\" w:author=\"producer\"><w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText> INNER </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r><w:r><w:t>inside</w:t></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r></w:ins></w:fldSimple>",
      "xml_sha256": "cf6900da46cba113384d7809a2421cc343e5951c7f54a92ae5881d9448d68df4",
      "setup": "existing parse_paragraph and parsed_field, assert real ordered_result Some before observations",
      "healthy_text": "beforeinside",
      "override": "Z",
      "override_expected": {
        "segments": [
          [
            "Z",
            null
          ]
        ],
        "owner": "actual outer Field identity"
      },
      "child_override": "after",
      "refresh_expected": "beforeafter"
    },
    "rows": [
      {
        "id": "DIRECT_STORED",
        "expect": "old stored triples, same descendants and formatting, one root"
      },
      {
        "id": "DIRECT_OVERRIDE",
        "expect": "literal Z pair and actual outer owner, same held account through reached ordered helper"
      },
      {
        "id": "WHOLE_EMPTY",
        "expect": "genuine acquisition failure or real same-owner refusal/poison yields whole empty, no prefix"
      },
      {
        "id": "UNIT_SOME",
        "expect": "beforeafter, then derived cache same, exact assignment order"
      },
      {
        "id": "UNIT_NONE",
        "expect": "actual original no-projection counterpart unchanged pair, independent finish still required"
      },
      {
        "id": "UNIT_REFUSED",
        "expect": "original pair unchanged, prior unrelated edits remain"
      },
      {
        "id": "NATIVE_CHECKED",
        "expect": "actual Err, original staging receiver unchanged, private partial candidate honestly observed"
      },
      {
        "id": "PREPARATION_CATCH",
        "expect": "old KeepStored conversion remains, otherwise successful outer root reports Body cause"
      },
      {
        "id": "OLD_ERROR",
        "expect": "independent old escaping cause wins after actual optional catch"
      },
      {
        "id": "ONE_OWNER",
        "expect": "update-all/REF/TOC/generated-tables/save/HTML share actual input owner; no generated bytes credited"
      },
      {
        "id": "SCOPED",
        "expect": "same actual operation identity, sticky retry, no new capacity/Source"
      },
      {
        "id": "BODY_REENTRY",
        "expect": "use unchanged T10 captured textbox literal under an actual retained wrapper, setup must prove real ordered owner and reached Body dispatch before claiming accounting coverage"
      }
    ],
    "mechanical_failure_policy": "real cfg(test) private channel limit/poison only, no default-budget support RED credit",
    "existing_vectors_preserved": [
      "record framing50/38/36",
      "raw/context B18 K124 limit2232",
      "same shared raw6 once/separate equal raw6 twice",
      "Q1326 foreign27+retained25 namespace52, old output44+69 separate",
      "Q1325 all current None same legacy policy"
    ],
    "selector_count": 21,
    "build_configurations": 4
  },
  "inherited_channel_literals": {
    "status": "SOURCE/LITERAL DERIVED ONLY, NOT RUNTIME",
    "W": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
    "K": 124,
    "literals": {
      "T": {
        "xml_or_slot": "<w:txbxContent><w:p/></w:txbxContent>",
        "utf8_bytes": 37,
        "sha256": "111be1ff4bd43b787d3354b157e5d0f25df20e69c2974733669eba21d85e1360"
      },
      "B": {
        "xml_or_slot": "<w:txbxContent><w:sectPr><w:pgSz w:w=\"not-a-number\"/></w:sectPr></w:txbxContent>",
        "utf8_bytes": 80,
        "sha256": "0af31d40b2f31816ba86a391fcaad31dcbe2a4cccc14fd4ba43e8cd72699f71b"
      },
      "held_raw_a": {
        "xml_or_slot": "<x:a/>",
        "utf8_bytes": 6,
        "sha256": "d42d44fe50e271f62c6e38aaa80ae017387b9111072b11157154c04e1631f096"
      },
      "held_raw_b": {
        "xml_or_slot": "<x:b/>",
        "utf8_bytes": 6,
        "sha256": "d6bf0bd06c65a11c4d3bd106d08ddb943950eeefd031abf368a534c3ff69faba"
      },
      "mixed_namespace_name": {
        "xml_or_slot": "xmlns:a",
        "utf8_bytes": 7,
        "sha256": "fcd9add0e4da33cac29dfd134a29a8af433ed233b5d0c95b86c1b286b5c9b1f6"
      },
      "mixed_namespace_value": {
        "xml_or_slot": "urn:k",
        "utf8_bytes": 5,
        "sha256": "3191d5a3b6711ee4a70971ff44183552b415094491ddd17b810506c7ca23137a"
      },
      "non_namespace_bag_name": {
        "xml_or_slot": "x:note",
        "utf8_bytes": 6,
        "sha256": "f8aa54331a41bf23fa7cec07877d6abb4a5b9a12d041bd7ca235d2e58e0326ac"
      },
      "non_namespace_bag_value": {
        "xml_or_slot": "v",
        "utf8_bytes": 1,
        "sha256": "4c94485e0c21ae6c41ce1dfe7b6bfaceea5ab68e40a2476f50208e526f506080"
      },
      "retained_property_model": {
        "xml_or_slot": "<w:rPr xmlns:q=\"urn:F405:model\"><w:i/><q:keep/></w:rPr>",
        "utf8_bytes": 55,
        "sha256": "a6affb324c42a634667fbac38753baf9dace9c70ade56a3a7910d1ef422be63f"
      },
      "recursive_math": {
        "xml_or_slot": "<m:oMath xmlns:m=\"http://schemas.openxmlformats.org/officeDocument/2006/math\" xmlns:x=\"urn:F405:model\"><m:f><m:num><m:r><m:t>A</m:t><x:keep/></m:r></m:num><m:den><m:rad><m:deg/><m:e><m:r><m:t>B</m:t></m:r></m:e></m:rad></m:den></m:f></m:oMath>",
        "utf8_bytes": 243,
        "sha256": "8336d8a932b42bf127530c7e3841b176446f0ff416c86d47f22365951cd66b15"
      },
      "valid_anchor_T": {
        "xml_or_slot": "<w:drawing xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:wp=\"http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing\" xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" xmlns:wps=\"http://schemas.microsoft.com/office/word/2010/wordprocessingShape\"><wp:anchor><wp:extent cx=\"10\" cy=\"20\"/><wp:docPr id=\"9\"/><wps:wsp><wps:spPr><a:prstGeom prst=\"rect\"/></wps:spPr><wps:txbx><w:txbxContent><w:p/></w:txbxContent></wps:txbx></wps:wsp></wp:anchor></w:drawing>",
        "utf8_bytes": 510,
        "sha256": "716d8e7adf61c4c6177fd97224f138e81d5742a86f7823d75a5ad7e84381b94b"
      },
      "optional_sdt_anchor_T": {
        "xml_or_slot": "<w:sdt xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:sdtPr/><w:sdtContent><w:p><w:r><w:drawing xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:wp=\"http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing\" xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" xmlns:wps=\"http://schemas.microsoft.com/office/word/2010/wordprocessingShape\"><wp:anchor><wp:extent cx=\"10\" cy=\"20\"/><wp:docPr id=\"9\"/><wps:wsp><wps:spPr><a:prstGeom prst=\"rect\"/></wps:spPr><wps:txbx><w:txbxContent><w:p/></w:txbxContent></wps:txbx></wps:wsp></wp:anchor></w:drawing></w:r></w:p></w:sdtContent></w:sdt>",
        "utf8_bytes": 657,
        "sha256": "1f4e0b1ad7f14345330658d60697e33c0dfca46db27dffd99b6d1f8c34ff8255"
      },
      "late_bad_section": {
        "xml_or_slot": "<w:sectPr xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:pgSz w:w=\"not-a-number\"/></w:sectPr>",
        "utf8_bytes": 120,
        "sha256": "8f5a920f38fbd0cec03ec213e0ae5765c8ee8adde91bb8ecf26f64c9af3901f3"
      }
    },
    "independent_vectors": {
      "simple_slots": {
        "raw_a": 6,
        "raw_b": 6,
        "dedicated_prefix_uri": 6,
        "B_model": 18,
        "capacity": 2232
      },
      "shared_one_blob_two_edges": 6,
      "two_independent_equal_raw_blobs": 12,
      "mixed_namespace_pair": 12,
      "non_namespace_pair": 0,
      "T": {
        "raw": 37,
        "namespace_expansion": 71,
        "closed": 108
      },
      "T_two_reached": {
        "raw": 74,
        "namespace_expansion": 142,
        "closed": 216,
        "attempts": 2
      },
      "B": {
        "raw": 80,
        "namespace_expansion": 71,
        "closed": 151,
        "expected_owning_payload": "w:pgSz/@w:w \"not-a-number\" is not an integer measurement"
      }
    },
    "finite_required_rows": [
      "genuine original Field plus replacement roots, every held alternative/slot",
      "equal MODEL bytes with different old normalized allowances",
      "different MODEL bytes with fixed old allowance",
      "zero raw/context capacity and zero/positive demand",
      "actual caught Body refusal followed by reached old escaping error",
      "same caught refusal with otherwise successful root",
      "ordinary caught parser Err without Body refusal",
      "same-owner next zero/positive output after refusal",
      "actual private Body mutex poison independent of old sink",
      "candidate-local edits versus real receiver/read-map/Source publication",
      "fresh root retry versus same scoped identity retry",
      "standalone Some/None plan state and inherited parent",
      "actual reached failed/overwritten Drawing Body attempts",
      "separate initial main record and namespace demands",
      "Q1326 actual foreign/retained maps and consumed receipts"
    ],
    "literal_join_rule": "All exact new literals are frozen here. Existing canonical T2/T3/T9/core/C/S1/S2 and Q1326 LITERALS2 remain immutable inputs. Channel private two-call discriminator uses genuine admitted context and reached existing parsers, not a guessed full-root runtime path. Full public counterparts preserve actual first frontier, never inherit its result by analogy.",
    "measurement": "Observe actual held-slot collector before it discards borrow metadata, real namespace admit and allocation sites, old resource_refused inputs/sink, true optional fallback, exact reached old Result and final publication. Lowered limit is only a private mechanical negative. No fake spent invoice or Source enrollment.",
    "all_unexecuted": true,
    "channel_call_protocol": {
      "carrier": "existing document::tests::fx405_capture_demand_and_priority and Native first-errors body, no new selector",
      "setup": "Ordinary genuine admit_word_input on exact fully declared SDT literal. Require its real admitted map/constructor context, not a synthetic Original map. Independently establish actual old no-account optional constructor result from same literal. Failed admission/old constructor is a setup frontier, not Body evidence.",
      "account": "Use actual separately initialized XML-root Body owner after that real admission. A private mechanical negative lowers ONLY its test-owned capture_limit to its accepted baseline before calling the same existing optional CT_Sdt constructor with the active parent. Exact Word/Field cursor/map eligibility is unchanged. No output/candidate establishes capacity.",
      "optional": "Run the actual existing optional constructor and its real internal old fallback. Assert Body state becomes refused at a reached selected closure and its affected allocation is prevented. Record returned Option/typed/raw outcome, do not require it to fabricate a root Result or predict which already optional internal projection consumes the failure. Existing old checker inputs remain exact.",
      "old_error": "After this real optional call, invoke the current actual CT_SectPr::from_xml_with_prefixes_owner_bindings_and_root reader on exact late_bad_section using its real Reader Start event and local W binding. Its direct old baseline is InvalidValue payload w:pgSz/@w:w \"not-a-number\" is not an integer measurement. Same caller-owned real result returns that reached old Err, not pending Body refusal. This private two-call channel discriminator is not advertised as a full public Native semantic result.",
      "otherwise_success": "Repeat optional call under separate genuine admitted owner with the same lowered limit but omit the old failing section reader. Actual otherwise-Ok root finalizer must return the selected Body diagnostic and withhold accepted publication. Do not infer full public atomicity.",
      "public_counterpart": "Existing Native first-error/Source work body also runs the whole corresponding valid-root document and actual mutation/import route, preserving first frontier. No old public Err is counted as support. Its actual returned branch is distinct evidence from this private controlled channel pair."
    }
  },
  "reentry_ordered_xml_children": "<w:fldSimple w:instr=\" OUTER \"><w:r><w:t>before</w:t></w:r><w:ins w:id=\"7\" w:author=\"producer\"><w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText> INNER </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r><w:sdt><w:sdtPr/><w:sdtContent><w:p><w:r><w:drawing xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:wp=\"http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing\" xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" xmlns:wps=\"http://schemas.microsoft.com/office/word/2010/wordprocessingShape\"><wp:anchor><wp:extent cx=\"10\" cy=\"20\"/><wp:docPr id=\"9\"/><wps:wsp><wps:spPr><a:prstGeom prst=\"rect\"/></wps:spPr><wps:txbx><w:txbxContent><w:p/></w:txbxContent></wps:txbx></wps:wsp></wp:anchor></w:drawing></w:r></w:p></w:sdtContent></w:sdt><w:r><w:t>inside</w:t></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r></w:ins></w:fldSimple>",
  "reentry_xml_sha256": "4f3ea40a4e5dd12483966c62adb9842792426c20c5950e386ed4c078dfbbcd48",
  "outer_current_override": "Z",
  "child_current_override": "after",
  "actual_setup": [
    "parse with existing real paragraph/Field fixture helpers",
    "assert ordered_result exists through actual existing owning test boundary",
    "assert genuine wrapper parse reaches actual selected text-box dispatch before channel coverage",
    "same initial source/ordered paragraph/normalized raw Arc identities before cloned amplification",
    "keep all actual old graph/resource/namespace errors and optional catches"
  ],
  "shared_amplification": {
    "fixed_clones": 8192,
    "source": "one actually parser-produced ordered Field with retained SDT/anchor T, current scalar override Z, shared FieldSource and ordered paragraph/normalized blob",
    "input": "8192 actual RunContent::Field entries in the original held document, no pre-serialization",
    "independent_bound": "derive B from the exact held-slot ledger before operation. Shared source/blob once, every actually owned cloned raw/context slot separately. Scalar caches/clone count supply0 capacity",
    "namespace_demand": "measure each actually reached physical T71 and all real other closure invoices under same owner, no per-Field root",
    "stop": "a setup failure, old error or unmet default bound is UNQUALIFIED, not semantic kill. Fixed count/literals remain unchanged pending Root design disposition"
  },
  "glossary_raw": {
    "xml": "<x:a xmlns:x=\"urn:k\"/>",
    "bytes": 22,
    "with_without_delta": 22,
    "K_delta": 2728
  },
  "old_error_literals": {
    "root": "root=\"&rootBad;\"",
    "body": "body=\"&bodyBad;\"",
    "valid": "ok",
    "retained_unbound": "<z:keep/>",
    "old_integer_cause": "w:pgSz/@w:w \"not-a-number\" is not an integer measurement"
  },
  "render_suffix": "F405 literal suffix after nested Field",
  "result_status": "All new controls UNCOMPILED/UNRUN. Exact old healthy output and first causes must be qualified independently before new implementation. No lower cfg(test) access assumed in dependency crates."
}
```

### Exact21 selectors and four build configurations

The following is embedded contract data. Paths inside it identify provenance or actual repository source, not a requirement to retain an author scratch artifact. The definitions and literal bytes are present here in full.

```json
{
  "authority": "proposed finite authoring/execution specification only, no runtime grant",
  "future_target": "/private/tmp/rdocx-s961-f405-target",
  "env": {
    "RUST_MIN_STACK": "8388608",
    "CARGO_TARGET_DIR": "/private/tmp/rdocx-s961-f405-target"
  },
  "cargo_existing_path": "/Users/atulsharma/.rustup/toolchains/1.97.1-aarch64-apple-darwin/bin/cargo",
  "builds": [
    {
      "cohort": "lower",
      "argv": [
        "/Users/atulsharma/.rustup/toolchains/1.97.1-aarch64-apple-darwin/bin/cargo",
        "test",
        "-p",
        "rdocx-oxml",
        "--lib",
        "--all-features",
        "--no-run",
        "--locked",
        "--offline",
        "--jobs",
        "2",
        "--message-format=json"
      ],
      "proposed_selectors_not_existing_tests": [
        "document::tests::fx405_body_metadata_lifecycle",
        "document::tests::fx405_capture_demand_and_priority",
        "document::tests::fx405_body_opening_preserves_root_and_late_error_order",
        "document::tests::fx405_capture_dispatch_accounts_attempted_and_final_records",
        "glossary::tests::fx405_glossary_keeps_assigned_body_input_separate_from_wrapper",
        "text::tests::fx405_recursive_publication_preserves_original_namespace_domains",
        "glossary::tests::fx405_equal_none_and_current_some_body_policy",
        "text::tests::fx405_raw_publication_forwards_maps_and_shared_accounts",
        "document::tests::fx405_actual_input_map_survives_raw_publication"
      ],
      "positive_exact_catalogue_per_selector": true,
      "individual_rows_required": true
    },
    {
      "cohort": "native",
      "argv": [
        "/Users/atulsharma/.rustup/toolchains/1.97.1-aarch64-apple-darwin/bin/cargo",
        "test",
        "-p",
        "rdocx",
        "--lib",
        "--all-features",
        "--no-run",
        "--locked",
        "--offline",
        "--jobs",
        "2",
        "--message-format=json"
      ],
      "proposed_selectors_not_existing_tests": [
        "document::tests::fx405_first_errors_and_retry",
        "document::tests::fx405_fresh_reopen_and_controls",
        "document::tests::fx405_current_body_namespace_guard",
        "document::tests::fx405_generated_body_optional_boundary_keeps_unknown_owner_errors",
        "document::tests::fx405_generated_body_gap_events_preserve_exact_payload"
      ],
      "positive_exact_catalogue_per_selector": true,
      "individual_rows_required": true
    },
    {
      "cohort": "regression",
      "argv": [
        "/Users/atulsharma/.rustup/toolchains/1.97.1-aarch64-apple-darwin/bin/cargo",
        "test",
        "-p",
        "rdocx",
        "--test",
        "regression_test",
        "--no-default-features",
        "--no-run",
        "--locked",
        "--offline",
        "--jobs",
        "2",
        "--message-format=json"
      ],
      "proposed_selectors_not_existing_tests": [
        "fx405_nested_empty_body_keeps_later_copy",
        "fx405_empty_cardinality_and_callbacks",
        "fx405_section_and_owner_boundaries",
        "fx405_placement_modes_keep_policy"
      ],
      "positive_exact_catalogue_per_selector": true,
      "individual_rows_required": true
    },
    {
      "cohort": "integration",
      "argv": [
        "/Users/atulsharma/.rustup/toolchains/1.97.1-aarch64-apple-darwin/bin/cargo",
        "test",
        "-p",
        "rdocx",
        "--test",
        "integration_test",
        "--no-default-features",
        "--no-run",
        "--locked",
        "--offline",
        "--jobs",
        "2",
        "--message-format=json"
      ],
      "proposed_selectors_not_existing_tests": [
        "fx405_formatter_order_and_atomicity",
        "fx405_current_import_effects",
        "fx405_source_work_and_sticky"
      ],
      "positive_exact_catalogue_per_selector": true,
      "individual_rows_required": true
    }
  ],
  "artifact_proof": [
    "exact claimed manifest_path",
    "lib/test kind/name",
    "profile.test",
    "actual features",
    "successful build-finished",
    "actual executable copied/hash before calls"
  ],
  "catalogue_args": [
    "--exact",
    "--list"
  ],
  "body_args": [
    "--exact",
    "--nocapture",
    "--test-threads=1"
  ],
  "stop": "build/catalogue/setup abnormality before dependent bodies, preserve first actual frontier, no automatic semantic RED from101",
  "configuration_revision": "public carriers now explicitly match current canonical no-default-features specification, earlier commands1 remains immutable history",
  "new_proposed_selectors": 3,
  "total_proposed_selectors": 21,
  "commands_are_unexecuted": true,
  "pinned_toolchain_bin": "/Users/atulsharma/.rustup/toolchains/1.97.1-aarch64-apple-darwin/bin",
  "environment_instruction": "At a separate future grant prepend pinned_toolchain_bin to PATH while preserving inherited PATH, authenticate rustc/cargo then. No current target access.",
  "channel_rows": "Q1330/Q1331 rows added within existing21 bodies only. Same configs and artifact safeguards, no extra binary/selector."
}
```

### Exact D6 amendment preservation and authority ledger

The following is embedded contract data. Paths inside it identify provenance or actual repository source, not a requirement to retain an author scratch artifact. The definitions and literal bytes are present here in full.

```json
{
  "authority": "bounded necessary D6 amendment only",
  "exact_text_replacements": [
    {
      "before": "    detached_content: Option<&BodyContent>,\n) -> Result<ParseCaptureWork<'static>>;",
      "after": "    detached_content: Option<&BodyContent>,\n    detached_table: Option<&CT_Tbl>,\n) -> Result<ParseCaptureWork<'static>>;"
    },
    {
      "before": "Add one concrete public lower factory with two real consumers, standalone layout and standalone measurement/sequence:",
      "after": "Add one concrete public lower factory for standalone layout, measurement/sequence and actual public detached-table layout:"
    },
    {
      "before": "A standalone layout_paragraph or measure_content also supplies the actual detached owner if it is not already in that forest.",
      "after": "A standalone layout_paragraph or measure_content also supplies the actual detached owner if it is not already in that forest. Public table::layout_table additionally supplies its actual borrowed detached CT_Tbl through the seventh factory operand as selected by Q1354 proposal8."
    },
    {
      "before": "At true standalone layout/sequence/measurement entries,",
      "after": "At true standalone layout/sequence/measurement and public detached-table entries,"
    }
  ],
  "only_API7_change": "append detached_table: Option<&CT_Tbl> to unimplemented for_layout, seventh input",
  "only_FORESTS7_change": "append actual detached-table root family",
  "OWNED7_change": "one standalone creator row amended plus bounded table continuation",
  "byte_exact_clean_components": {
    "PRESERVED-PROJECTION-CLOSURE7.md": {
      "bytes": 8382,
      "sha256": "82aaeb7cb0abc3d5ef5c07c8531a74d4734fcd9a653a9ada8a00b046a5292224"
    },
    "EMISSION-JOINS7.md": {
      "bytes": 4798,
      "sha256": "4f04d99e365de1244e5fd0351165702c84f207c0b1fb1f9806c53f0d344ff1e6"
    },
    "Q460-RECURSIVE-PUBLICATION-PROPOSAL5.md": {
      "bytes": 54271,
      "sha256": "c7a8779db81a2362a7ac95446dd07fe138cc0a794215fe0acf582a4b891d1cff"
    },
    "CREATOR-ACCEPTORS7.md": {
      "bytes": 8377,
      "sha256": "30d61d75826b9287ce0b21d0851f9ebe76cf1ab64eacff65df21480e174e7f3b"
    },
    "LITERALS7.json": {
      "bytes": 15874,
      "sha256": "557f639d41525355fa3384c4ae884a771df5f7b0d2a097f2afc91fbddf66a8ca"
    },
    "Q460-CLOSURE-COMMANDS5.json": {
      "bytes": 5070,
      "sha256": "a338c327aa598355a251b20643afbfdb9c727b8724d137c50da17eed8b0475e2"
    }
  },
  "canonical_prefix": {
    "bytes": 86863,
    "sha256": "db57a9337c9116737780d519bf07bee81c9c94dbc9ac60fd4c32aecdb782dc7a"
  },
  "no_self_review_or_execution": true
}
```

### Complete reviewed actual lexical caller discovery inventory

This is the unchanged complete CALLERS7 discovery record, including tests/declarations. Its explicit production dispositions are the reviewed OWNED-CLOSURE8/current operative routes above. It is not an inference that every lexical hit is shipping or already migrated. Actual Base updates require affected rebind.

```json
{
  "authority": "complete lexical occurrence census, including tests and declarations. Production dispositions are explicit in OWNED-CLOSURE7 and proposal7, not inferred from this regex inventory.",
  "groups": {
    "selected_field_methods": [
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 2502,
        "source": "match field.cached_result_owner_projection() {"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 18569,
        "source": "field.validate_for_attachment()?;"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 18582,
        "source": "if let Some(owner) = field.cached_result_owner_projection()? {"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 74837,
        "source": ".source_replacement()"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 74951,
        "source": ".source_replacement()"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 82549,
        "source": "let (original, replacement) = field.source_replacement().unwrap().unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 82580,
        "source": "let pair = field.source_replacement().unwrap().unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 82598,
        "source": "let pair = field.source_replacement().unwrap().unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 85569,
        "source": "field.cached_result_owner_projection().unwrap().is_some(),"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 97407,
        "source": "assert!(field.cached_result_owner_projection().unwrap().is_some());"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 97411,
        "source": "let error = field.cached_result_owner_projection().unwrap_err();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 109302,
        "source": ".cached_display_segments()"
      },
      {
        "path": "crates/rdocx/src/field.rs",
        "line": 653,
        "source": ".validate_for_attachment()"
      },
      {
        "path": "crates/rdocx/src/field.rs",
        "line": 1353,
        "source": "let Some((raw, _)) = field.source_replacement()? else {"
      },
      {
        "path": "crates/rdocx/src/field.rs",
        "line": 3382,
        "source": ".source_replacement()"
      },
      {
        "path": "crates/rdocx/src/field.rs",
        "line": 3651,
        "source": ".source_replacement()"
      },
      {
        "path": "crates/rdocx/src/field.rs",
        "line": 4417,
        "source": "candidate.set_cached_runs_with_comment_ranges(runs.clone(), comment_ranges.clone())?;"
      },
      {
        "path": "crates/rdocx/src/field.rs",
        "line": 18084,
        "source": "if let Err(error) = field.validate_for_attachment() {"
      },
      {
        "path": "crates/rdocx/src/field.rs",
        "line": 18086,
        "source": ".source_replacement()?"
      },
      {
        "path": "crates/rdocx/src/field.rs",
        "line": 18119,
        "source": "field.normalize_cached_result_owner()?;"
      },
      {
        "path": "crates/rdocx/src/field.rs",
        "line": 18135,
        "source": "let prepared = field.cached_result_owner_projection()?;"
      },
      {
        "path": "crates/rdocx/src/field.rs",
        "line": 19323,
        "source": "let prepared = field.cached_result_owner_projection()?;"
      },
      {
        "path": "crates/rdocx/src/field.rs",
        "line": 19358,
        "source": "let segments = field.cached_display_segments();"
      },
      {
        "path": "crates/rdocx/src/field.rs",
        "line": 22383,
        "source": "&& let Some((source, replacement)) = field.source_replacement()?"
      },
      {
        "path": "crates/rdocx/src/field.rs",
        "line": 22776,
        "source": "field.set_cached_runs_with_comment_ranges("
      },
      {
        "path": "crates/rdocx/src/field.rs",
        "line": 22786,
        "source": "field.refresh_cached_field_projection();"
      },
      {
        "path": "crates/rdocx/src/field.rs",
        "line": 22788,
        "source": "field.normalize_cached_result_owner()?;"
      },
      {
        "path": "crates/rdocx/src/field.rs",
        "line": 38233,
        "source": ".cached_display_segments()"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 764,
        "source": "if retain_raw && let Ok(Some((_, source_xml))) = field.source_replacement() {"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 4241,
        "source": "let prepared = field.cached_result_owner_projection().map_err(|error| {"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 12999,
        "source": ".validate_for_attachment()"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 13013,
        "source": ".normalize_cached_result_owner()"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 41109,
        "source": "parent.cached_result_owner_projection().unwrap().is_some()"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 41112,
        "source": "parent.refresh_cached_field_projection();"
      },
      {
        "path": "crates/rdocx-html/src/lib.rs",
        "line": 483,
        "source": "assert!(field.source_replacement().unwrap().is_some());"
      },
      {
        "path": "crates/rdocx-html/src/lib.rs",
        "line": 486,
        "source": ".cached_result_owner_projection()"
      },
      {
        "path": "crates/rdocx-html/src/lib.rs",
        "line": 620,
        "source": "assert!(field.cached_result_owner_projection().unwrap().is_some());"
      },
      {
        "path": "crates/rdocx-html/src/lib.rs",
        "line": 701,
        "source": "assert!(field.cached_result_owner_projection().unwrap().is_some());"
      },
      {
        "path": "crates/rdocx-html/src/lib.rs",
        "line": 751,
        "source": "let owner = owners[0].cached_result_owner_projection().unwrap().unwrap();"
      },
      {
        "path": "crates/rdocx-html/src/lib.rs",
        "line": 878,
        "source": ".cached_result_owner_projection()"
      },
      {
        "path": "crates/rdocx-html/src/lib.rs",
        "line": 1060,
        "source": "field.cached_result_owner_projection().unwrap().is_some(),"
      },
      {
        "path": "crates/rdocx-html/src/lib.rs",
        "line": 1172,
        "source": "prepared.cached_result_owner_projection().unwrap().is_some(),"
      },
      {
        "path": "crates/rdocx-html/src/lib.rs",
        "line": 1528,
        "source": "assert!(field.cached_result_owner_projection().unwrap().is_some());"
      },
      {
        "path": "crates/rdocx-html/src/lib.rs",
        "line": 1535,
        "source": ".cached_result_owner_projection()"
      },
      {
        "path": "crates/rdocx-html/src/lib.rs",
        "line": 1573,
        "source": ".normalize_cached_result_owner()"
      },
      {
        "path": "crates/rdocx-html/src/lib.rs",
        "line": 1694,
        "source": "assert!(field.cached_result_owner_projection().unwrap().is_some());"
      },
      {
        "path": "crates/rdocx-html/src/lib.rs",
        "line": 2273,
        "source": "assert!(field.source_replacement().unwrap().is_none());"
      },
      {
        "path": "crates/rdocx-html/src/emitter.rs",
        "line": 51,
        "source": "node.refresh_cached_field_projection();"
      },
      {
        "path": "crates/rdocx-html/src/emitter.rs",
        "line": 59,
        "source": "node.normalize_cached_result_owner().ok()?;"
      },
      {
        "path": "crates/rdocx-html/src/emitter.rs",
        "line": 532,
        "source": "let owner = match field.cached_result_owner_projection() {"
      },
      {
        "path": "crates/rdocx-html/src/markdown.rs",
        "line": 1176,
        "source": "match field.cached_result_owner_projection() {"
      }
    ],
    "native_validator": [
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 29705,
        "source": "pub(crate) fn validate_model_resource_limits(&self) -> Result<()> {"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 31969,
        "source": "self.validate_model_resource_limits()?;"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 32744,
        "source": "self.validate_model_resource_limits()?;"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 32794,
        "source": "document.validate_model_resource_limits()?;"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 32977,
        "source": "self.validate_model_resource_limits()?;"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 33066,
        "source": "self.validate_model_resource_limits()?;"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 41197,
        "source": "self.validate_model_resource_limits()?;"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 41239,
        "source": "self.validate_model_resource_limits()?;"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 41296,
        "source": "self.validate_model_resource_limits()?;"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 41363,
        "source": "self.validate_model_resource_limits()?;"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 41435,
        "source": "self.validate_model_resource_limits()?;"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 48723,
        "source": "self.validate_model_resource_limits()?;"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 80171,
        "source": "assert!(document.validate_model_resource_limits().is_err());"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 105348,
        "source": "let admitted = document.validate_model_resource_limits().unwrap_err();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 105358,
        "source": "document.validate_model_resource_limits()?;"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 105365,
        "source": "left.validate_model_resource_limits()?;"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 105366,
        "source": "right.validate_model_resource_limits()?;"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 105989,
        "source": "let left_limit = left.validate_model_resource_limits().unwrap_err();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 105990,
        "source": "let right_limit = right.validate_model_resource_limits().unwrap_err();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 106050,
        "source": "left.validate_model_resource_limits()?;"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 106054,
        "source": "right.validate_model_resource_limits()?;"
      },
      {
        "path": "crates/rdocx/src/field.rs",
        "line": 4592,
        "source": "self.validate_model_resource_limits()?;"
      },
      {
        "path": "crates/rdocx/src/template.rs",
        "line": 2710,
        "source": "document.validate_model_resource_limits()?;"
      },
      {
        "path": "crates/rdocx/src/template.rs",
        "line": 4050,
        "source": ".validate_model_resource_limits()"
      }
    ],
    "layout_crossings": [
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 32579,
        "source": "let mut layout = rdocx_layout::layout_document_with_reusable_engine(engine, &input)?;"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 32644,
        "source": "let mut layout = rdocx_layout::layout_document_with_reusable_engine(&mut engine, &input)?;"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 32713,
        "source": "rdocx_layout::layout_document_with_reusable_engine(&mut engine, &input)?"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 32721,
        "source": "rdocx_layout::layout_document_with_reusable_engine(engine, &input)?"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 57516,
        "source": "let mut layout = rdocx_layout::layout_document_with_reusable_engine(&mut engine, &input)?;"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 57556,
        "source": "let mut layout = rdocx_layout::layout_document_with_reusable_engine(engine, &input)?;"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 57598,
        "source": "let mut layout = rdocx_layout::layout_document_with_reusable_engine(engine, &input)?;"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 57706,
        "source": "let mut layout = rdocx_layout::layout_document_with_reusable_engine(&mut engine, &input)?;"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 58774,
        "source": "snapshot.set_navigation_failure(&input, error.to_string())?;"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 65887,
        "source": "rdocx_layout::measure_content_deterministic(&input, &alias, 468.0, None).unwrap(),"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 112251,
        "source": ".set_navigation_exclusions(&input, vec![(path.clone(), vec![99])])"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 112255,
        "source": ".set_navigation_exclusions(&input, vec![(path.clone(), vec![0])])"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 112258,
        "source": "let current = rdocx_layout::engine::evaluate_sequence_fields(&input).unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 112266,
        "source": "assert!(rdocx_layout::engine::evaluate_sequence_fields(&input).is_err());"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 112294,
        "source": ".set_navigation_exclusions(&input, vec![(path, vec![0])])"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 112317,
        "source": ".set_navigation_failure(&input, String::new())"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 112321,
        "source": ".set_navigation_failure(&input, \"ambiguous generated owner\".into())"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 112324,
        "source": "let sequences = rdocx_layout::engine::evaluate_sequence_fields(&input).unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 112345,
        "source": "assert!(rdocx_layout::engine::evaluate_sequence_fields(&input).is_err());"
      },
      {
        "path": "crates/rdocx/src/field.rs",
        "line": 3089,
        "source": "let mut snapshot = rdocx_layout::engine::evaluate_sequence_fields(input)?;"
      },
      {
        "path": "crates/rdocx/src/field.rs",
        "line": 3166,
        "source": "snapshot.set_navigation_exclusions(input, exclusions)?;"
      },
      {
        "path": "crates/rdocx/src/field.rs",
        "line": 3205,
        "source": "let snapshot = rdocx_layout::engine::evaluate_sequence_fields(&input)"
      },
      {
        "path": "crates/rdocx/src/field.rs",
        "line": 12793,
        "source": "rdocx_layout::engine::evaluate_sequence_fields(&document.build_layout_input()?).map_err("
      },
      {
        "path": "crates/rdocx/src/field.rs",
        "line": 16341,
        "source": "let snapshot = rdocx_layout::engine::evaluate_sequence_fields(&input)?;"
      },
      {
        "path": "crates/rdocx/src/field.rs",
        "line": 37934,
        "source": "let snapshot = rdocx_layout::engine::evaluate_sequence_fields(&document.build_layout_input()?)"
      },
      {
        "path": "crates/rdocx/src/field.rs",
        "line": 38663,
        "source": "let snapshot = rdocx_layout::engine::evaluate_sequence_fields(&document.build_layout_input()?)"
      },
      {
        "path": "crates/rdocx-layout/src/lib.rs",
        "line": 131,
        "source": "pub fn set_navigation_exclusions("
      },
      {
        "path": "crates/rdocx-layout/src/lib.rs",
        "line": 164,
        "source": "pub fn set_navigation_failure(&mut self, input: &LayoutInput, message: String) -> Result<()> {"
      },
      {
        "path": "crates/rdocx-layout/src/lib.rs",
        "line": 168,
        "source": "self.set_navigation_exclusions(input, Vec::new())?;"
      },
      {
        "path": "crates/rdocx-layout/src/lib.rs",
        "line": 652,
        "source": "pub fn layout_document_with_reusable_engine("
      },
      {
        "path": "crates/rdocx-layout/src/lib.rs",
        "line": 734,
        "source": "pub fn measure_content_deterministic("
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 1654,
        "source": "pub fn evaluate_sequence_fields(input: &LayoutInput) -> Result<crate::WordSequenceSnapshot> {"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 20659,
        "source": "crate::measure_content_deterministic(&input, &content, 468.0, None).unwrap();"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 20712,
        "source": "crate::layout_document_with_reusable_engine(engine, input)"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 20819,
        "source": "let missing = crate::layout_document_with_reusable_engine(&mut engine, &input).unwrap();"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 20828,
        "source": "crate::layout_document_with_reusable_engine(&mut engine, &clean)"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 20859,
        "source": "let snapshot = evaluate_sequence_fields(&input).unwrap();"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 20934,
        "source": "let snapshot = evaluate_sequence_fields(&input).unwrap();"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 21088,
        "source": "let snapshot = evaluate_sequence_fields(&input).unwrap();"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 21155,
        "source": "let old = Arc::new(evaluate_sequence_fields(&input).unwrap());"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 21184,
        "source": "let equivalent = Arc::new(evaluate_sequence_fields(&input).unwrap());"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 21187,
        "source": "Arc::new(evaluate_sequence_fields(&input).unwrap())"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 21198,
        "source": "assert!(evaluate_sequence_fields(&input).is_err());"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 21232,
        "source": "let snapshot = evaluate_sequence_fields(&input).unwrap();"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 21263,
        "source": "let unchanged = evaluate_sequence_fields(&input).unwrap();"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 21273,
        "source": "let changed = evaluate_sequence_fields(&input).unwrap();"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 21303,
        "source": "let snapshot = evaluate_sequence_fields(&input).unwrap();"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 21356,
        "source": "let snapshot = evaluate_sequence_fields(&input).unwrap();"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 21405,
        "source": "let revised = evaluate_sequence_fields(&input).unwrap();"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 37767,
        "source": "let held = crate::layout_document_with_reusable_engine(&mut engine, &input).unwrap();"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 37802,
        "source": "crate::layout_document_with_reusable_engine(&mut engine, &input).unwrap();"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 39027,
        "source": "let after = crate::layout_document_with_reusable_engine(&mut engine, &plain_input).unwrap();"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 39415,
        "source": "crate::layout_document_with_reusable_engine(&mut engine, &input)"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 39527,
        "source": "let warm = crate::layout_document_with_reusable_engine(&mut engine, &input).unwrap();"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 39556,
        "source": "crate::layout_document_with_reusable_engine(&mut engine, &input).unwrap();"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 39588,
        "source": "let warm = crate::layout_document_with_reusable_engine(&mut engine, &input).unwrap();"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 39619,
        "source": "let center = crate::layout_document_with_reusable_engine(&mut engine, &input).unwrap();"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 39636,
        "source": "let warm = crate::layout_document_with_reusable_engine(&mut engine, &input).unwrap();"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 39825,
        "source": "crate::layout_document_with_reusable_engine(&mut engine, &input).unwrap();"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 39826,
        "source": "let warm = crate::layout_document_with_reusable_engine(&mut engine, &input).unwrap();"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 39870,
        "source": "let mut snapshot = evaluate_sequence_fields(&input).unwrap();"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 39872,
        "source": ".set_navigation_exclusions(&input, Vec::new())"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 41141,
        "source": "let context_snapshot = evaluate_sequence_fields(&input).unwrap();"
      }
    ],
    "render_preparation_projection": [
      {
        "path": "crates/rdocx-html/src/lib.rs",
        "line": 492,
        "source": "assert!(crate::emitter::prepare_field_display(field).is_some());"
      },
      {
        "path": "crates/rdocx-html/src/lib.rs",
        "line": 566,
        "source": "assert!(crate::emitter::prepare_field_display(field).is_some());"
      },
      {
        "path": "crates/rdocx-html/src/lib.rs",
        "line": 624,
        "source": "assert!(crate::emitter::prepare_field_display(&field).is_none());"
      },
      {
        "path": "crates/rdocx-html/src/lib.rs",
        "line": 762,
        "source": "assert!(crate::emitter::prepare_field_display(owners[0]).is_some());"
      },
      {
        "path": "crates/rdocx-html/src/lib.rs",
        "line": 875,
        "source": "let prepared = crate::emitter::prepare_field_display(field).expect(name);"
      },
      {
        "path": "crates/rdocx-html/src/lib.rs",
        "line": 1151,
        "source": "let prepared = crate::emitter::prepare_field_display(field);"
      },
      {
        "path": "crates/rdocx-html/src/lib.rs",
        "line": 1406,
        "source": "let prepared = crate::emitter::prepare_field_display(&field).expect(&name);"
      },
      {
        "path": "crates/rdocx-html/src/lib.rs",
        "line": 1494,
        "source": "let prepared = crate::emitter::prepare_field_display(&field).expect(name);"
      },
      {
        "path": "crates/rdocx-html/src/lib.rs",
        "line": 1580,
        "source": "crate::emitter::prepare_field_display(&field).is_none(),"
      },
      {
        "path": "crates/rdocx-html/src/lib.rs",
        "line": 1632,
        "source": "let prepared = crate::emitter::prepare_field_display(&field).expect(&name);"
      },
      {
        "path": "crates/rdocx-html/src/lib.rs",
        "line": 1700,
        "source": "assert!(crate::emitter::prepare_field_display(&field).is_none());"
      },
      {
        "path": "crates/rdocx-html/src/emitter.rs",
        "line": 19,
        "source": "pub(crate) fn prepare_field_display(field: &Field) -> Option<Field> {"
      },
      {
        "path": "crates/rdocx-html/src/emitter.rs",
        "line": 377,
        "source": ".then(|| prepare_field_display(field))"
      },
      {
        "path": "crates/rdocx-html/src/emitter.rs",
        "line": 390,
        "source": "emit_prepared_field("
      },
      {
        "path": "crates/rdocx-html/src/emitter.rs",
        "line": 523,
        "source": "fn emit_prepared_field("
      },
      {
        "path": "crates/rdocx-html/src/markdown.rs",
        "line": 1136,
        "source": ".then(|| crate::emitter::prepare_field_display(field))"
      },
      {
        "path": "crates/rdocx-html/src/markdown.rs",
        "line": 1143,
        "source": "let mut current = collect_field_segments("
      }
    ],
    "selected_public_readers_writers": [
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 5397,
        "source": ".to_xml()"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 9573,
        "source": "/// `document.to_xml()` at open. Later reuse must serialize to these bytes."
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 9627,
        "source": "CT_Document::from_xml(xml).ok().map(DocumentModel::unproved)"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 10326,
        "source": "let fresh = source.and_then(|xml| CT_Document::from_xml(xml).ok());"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 10381,
        "source": "&& document.document.to_xml().ok() == full.document.to_xml().ok(),"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 10555,
        "source": ".to_xml()"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 10561,
        "source": ".to_xml()"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 10567,
        "source": ".to_xml()"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 10573,
        "source": ".to_xml()"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 10579,
        "source": ".to_xml()"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 10677,
        "source": "left.to_xml(&mut left_xml).is_ok()"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 10678,
        "source": "&& right.to_xml(&mut right_xml).is_ok()"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 10694,
        "source": "left.to_xml(&mut left_xml).is_ok()"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 10695,
        "source": "&& right.to_xml(&mut right_xml).is_ok()"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 11049,
        "source": "let parsed = CT_P::from_xml_fragment(xml)?;"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 11651,
        "source": "if source_frame.to_xml().ok() != normal_frame.to_xml().ok() {"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 12336,
        "source": "let frame = CT_Document::from_xml(&shell).ok()?;"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 12828,
        "source": "frame.to_xml()?"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 13913,
        "source": "let mut parsed = CT_Document::from_xml(&xml).ok()?;"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 13924,
        "source": "let actual = parsed.to_xml().ok()?;"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 13933,
        "source": "let expected = frame.to_xml().ok()?;"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 13983,
        "source": "let parsed = CT_Document::from_xml(&shell).ok()?;"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 13987,
        "source": "(parsed.to_xml().ok().as_deref() == Some(shell.as_slice())).then_some(parsed)"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 13998,
        "source": "let mut parsed = CT_Document::from_xml(&xml).ok()?;"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 14058,
        "source": "let mut parsed = CT_Document::from_xml(&xml).ok()?;"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 14077,
        "source": "let shell = CT_Document::from_xml(&shell_xml).ok()?;"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 14082,
        "source": "let emptied = parsed.to_xml().ok()?;"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 14085,
        "source": "let expected_shell = shell.to_xml().ok()?;"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 15137,
        "source": "let document = CT_Document::from_xml(&retained)?;"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 16292,
        "source": "match CT_P::from_xml_fragment_checked(&paragraph) {"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 17832,
        "source": "let document = CT_Document::from_xml(&wrapped)?;"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 17852,
        "source": "let xml = document.to_xml()?;"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 19050,
        "source": "CT_Document::from_xml(&xml)?"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 19058,
        "source": "let whole = CT_Document::from_xml(&xml).expect(\"proved source parses whole\");"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 19061,
        "source": "parsed.to_xml().ok(),"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 19062,
        "source": "whole.to_xml().ok(),"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 19101,
        "source": "rdocx_oxml::comments::CT_Comments::from_xml(&xml)?"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 19115,
        "source": "rdocx_oxml::footnotes::CT_Footnotes::from_xml(&xml)?"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 19121,
        "source": "rdocx_oxml::glossary::CT_GlossaryDocument::from_xml(&xml)?,"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 19320,
        "source": "StoryKind::Footnote => notes.to_xml_footnotes()?,"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 19321,
        "source": "StoryKind::Endnote => notes.to_xml_endnotes()?,"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 20449,
        "source": "CT_Document::from_xml(&wrapped)?"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 20485,
        "source": "CT_P::from_xml_fragment(&closed)?"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 29349,
        "source": "if let Err(current) = inline.to_xml(&mut writer).map_err(Error::from) {"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 29359,
        "source": "if let Err(current) = anchor.to_xml(&mut writer).map_err(Error::from) {"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 29944,
        "source": "crate::field::patch_bookmark_ids(&self.document.to_xml()?, &remap)?;"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 29946,
        "source": "crate::document::DocumentModel::unproved(CT_Document::from_xml(&updated)?);"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 29960,
        "source": "|| read.to_xml(&mut quick_xml::Writer::new(&mut xml)).is_err()"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 30029,
        "source": "let xml = self.document.to_xml()?;"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 30032,
        "source": "crate::document::DocumentModel::unproved(CT_Document::from_xml(&updated)?);"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 30205,
        "source": "let fresh = CT_Document::from_xml(source).ok();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 30218,
        "source": "CT_Document::from_xml(source).ok().as_ref() == Some(&*self.document);"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 30305,
        "source": "let xml = document.to_xml()?;"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 30691,
        "source": "CT_Document::from_xml(xml).ok().as_ref() == Some(&*self.document)"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 31189,
        "source": "crate::document::DocumentModel::unproved(CT_Document::from_xml(&updated)?);"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 31382,
        "source": "crate::document::DocumentModel::unproved(CT_Document::from_xml(&updated)?);"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 32128,
        "source": "None => CT_Document::from_xml(doc_xml)?,"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 32327,
        "source": "rdocx_oxml::footnotes::CT_Footnotes::from_xml(xml).unwrap_or_default()"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 32352,
        "source": "rdocx_oxml::comments::CT_Comments::from_xml(xml)?"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 33121,
        "source": "&& let Ok(notes) = rdocx_oxml::footnotes::CT_Footnotes::from_xml(source)"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 33283,
        "source": ".and_then(|xml| rdocx_oxml::comments::CT_Comments::from_xml(xml).ok())"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 33818,
        "source": "CT_Document::from_xml(&[head.as_slice(), record.tail.as_slice()].concat()).ok()?;"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 33821,
        "source": "|| shell.to_xml().ok()? != canonical_shell.to_xml().ok()?"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 33876,
        "source": "let frame = CT_Document::from_xml(&[head.as_slice(), tail.as_slice()].concat()).ok()?;"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 33878,
        "source": "|| frame.to_xml().ok()? != normal.frame.get()?.as_ref()?.to_xml().ok()?"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 34153,
        "source": "CT_Document::from_xml(source).ok().as_ref() == Some(&*self.document)"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 34218,
        "source": "let Ok(xml) = self.document.to_xml() else {"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 34226,
        "source": "if parsed.to_xml().ok().as_ref() != Some(&xml) {"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 34658,
        "source": "self.package.set_part(part_name, settings.to_xml()?);"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 34705,
        "source": "self.package.set_part(part_name, web_settings.to_xml()?);"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 34720,
        "source": "theme.to_xml().map_err(|error| {"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 34735,
        "source": "self.package.set_part(part_name, table.to_xml()?);"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 34784,
        "source": "self.package.set_part(&part_name, comments.to_xml()?);"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 34807,
        "source": "self.package.set_part(part_name, glossary.to_xml()?);"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 34935,
        "source": "rdocx_oxml::footnotes::CT_Footnotes::from_xml(existing_xml)?"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 35025,
        "source": "footnotes.to_xml_footnotes()?"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 35078,
        "source": "(comments.to_xml()?, None)"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 35133,
        "source": "let fresh = existing_document_xml.and_then(|xml| CT_Document::from_xml(xml).ok());"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 35148,
        "source": "let fresh = existing_document_xml.and_then(|xml| CT_Document::from_xml(xml).ok());"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 35162,
        "source": "let parsed = existing_document_xml.and_then(|xml| CT_Document::from_xml(xml).ok());"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 35386,
        "source": "self.footnotes = Arc::new(rdocx_oxml::footnotes::CT_Footnotes::from_xml(xml)?);"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 35389,
        "source": "self.footnotes = Arc::new(rdocx_oxml::footnotes::CT_Footnotes::from_xml(xml)?);"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 35405,
        "source": "rdocx_oxml::comments::CT_Comments::from_xml(xml)?"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 35774,
        "source": "candidate.document.to_xml()?;"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 35816,
        "source": "self.theme.as_deref()?.to_xml().ok()?"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 35834,
        "source": ".to_xml()"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 36375,
        "source": "let ids = drawing_ids_in_xml(&glossary.to_xml()?)?;"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 36672,
        "source": "let mut paragraph = CT_P::from_xml_fragment(&closed)?;"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 36782,
        "source": "Ok(CT_P::from_xml_fragment(&closed)?)"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 37938,
        "source": "let text = CT_P::from_xml_fragment(&xml)?.accepted_text();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 37968,
        "source": "self.document.to_xml()?,"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 38082,
        "source": "let canonical = self.document.to_xml()?;"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 38730,
        "source": "let original_paragraph = CT_P::from_xml_fragment(snapshot.xml())?;"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 39301,
        "source": "let paragraph = CT_P::from_xml_fragment(&item.xml)?;"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 39729,
        "source": "let paragraph = CT_P::from_xml_fragment(&closed)?;"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 40478,
        "source": "let document = CT_Document::from_xml(&wrapped)?;"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 40556,
        "source": "let paragraph = CT_P::from_xml_fragment(snapshot.xml())?;"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 40561,
        "source": "run.to_xml(&mut Writer::new(&mut bytes))?;"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 40629,
        "source": "CT_P::from_xml_fragment(&xml)?;"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 40654,
        "source": "let paragraph = CT_P::from_xml_fragment(&xml)?;"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 40659,
        "source": "run.to_xml(&mut Writer::new(&mut bytes))?;"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 40755,
        "source": "let parsed = CT_P::from_xml_fragment(&xml)?;"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 41186,
        "source": "section.properties().to_xml(&mut Writer::new(&mut bytes))?;"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 41209,
        "source": "let paragraph = CT_P::from_xml_fragment_checked(xml.as_bytes())?;"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 41241,
        "source": "let mut paragraph = CT_P::from_xml_fragment(snapshot.xml())?;"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 41260,
        "source": "current.to_xml(&mut Writer::new(&mut current_xml))?;"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 41471,
        "source": "current.properties().to_xml(&mut Writer::new(&mut bytes))?;"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 41519,
        "source": "let mut parsed = CT_Document::from_xml(&wrapped)?;"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 42005,
        "source": "let parsed = CT_Document::from_xml(&wrapped)?;"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 42194,
        "source": "let parsed = CT_Document::from_xml(&wrapped)?;"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 42385,
        "source": "let paragraph = CT_P::from_xml_fragment(snapshot.xml())?;"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 42531,
        "source": "let mut paragraph = CT_P::from_xml_fragment(snapshot.xml())?;"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 42593,
        "source": "crate::document::DocumentModel::unproved(CT_Document::from_xml(&updated)?);"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 43481,
        "source": "None => rdocx_oxml::footnotes::CT_Footnotes::new().to_xml_endnotes()?,"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 43483,
        "source": "let existing = rdocx_oxml::footnotes::CT_Footnotes::from_xml(&source)?;"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 43680,
        "source": "rdocx_oxml::footnotes::CT_Footnotes::new().to_xml_footnotes()?"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 43682,
        "source": "None => rdocx_oxml::footnotes::CT_Footnotes::new().to_xml_endnotes()?,"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 43684,
        "source": "let parsed = rdocx_oxml::footnotes::CT_Footnotes::from_xml(&source)?;"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 44162,
        "source": "self.comments = Some(Arc::new(rdocx_oxml::comments::CT_Comments::from_xml("
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 44221,
        "source": "notes.to_xml_footnotes()?"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 44223,
        "source": "notes.to_xml_endnotes()?"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 44329,
        "source": "rdocx_oxml::footnotes::CT_Footnotes::from_xml(&updated)?;"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 44388,
        "source": "endnotes = rdocx_oxml::footnotes::CT_Footnotes::from_xml(xml)?;"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 44594,
        "source": "Some(Cow::Owned(self.document.to_xml()?))"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 45142,
        "source": ".to_xml(&mut Writer::new(&mut xml))?;"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 45163,
        "source": "let mut content = CT_Document::from_xml(&wrapped)?"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 45600,
        "source": "let xml = candidate.document.to_xml()?;"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 45916,
        "source": "let xml = candidate.document.to_xml()?;"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 46060,
        "source": "stored.to_xml(&mut Writer::new(&mut stored_xml))?;"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 46061,
        "source": "let incoming = CT_P::from_xml_fragment_checked(xml.as_bytes())?;"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 46120,
        "source": "let referenced_before = xml_attribute_values(&candidate.document.to_xml()?)?;"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 46122,
        "source": "let referenced_after = xml_attribute_values(&candidate.document.to_xml()?)?;"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 46154,
        "source": "let referenced_before = xml_attribute_values(&candidate.document.to_xml()?)?;"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 46158,
        "source": "let referenced_after = xml_attribute_values(&candidate.document.to_xml()?)?;"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 46304,
        "source": "let source = self.document.to_xml()?;"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 46390,
        "source": "let references = word_chart_references(&self.document.to_xml()?)?;"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 46501,
        "source": "candidate.document.to_xml()?;"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 47016,
        "source": "resize_story_pictures(&candidate.document.to_xml()?, rel_id, cx, cy)?;"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 47508,
        "source": "CT_Drawing::anchor(anchor).to_xml(&mut writer)?;"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 47865,
        "source": "let empty_header = CT_HdrFtr::new().to_xml_header()?;"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 48328,
        "source": "hdr_ftr.to_xml_header()"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 48330,
        "source": "hdr_ftr.to_xml_footer()"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 50504,
        "source": "|| xml_references_style(&self.document.to_xml()?, style_id)?"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 52747,
        "source": ".to_xml()"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 53171,
        "source": ".to_xml()?;"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 53397,
        "source": ".to_xml()?;"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 55005,
        "source": "let xml = candidate.document.to_xml()?;"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 55309,
        "source": "let written = CT_Document::from_xml(xml)?.to_xml()?;"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 55312,
        "source": "Ok(CT_Document::from_xml(&written)?)"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 55315,
        "source": "let current = self.document.to_xml()?;"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 55338,
        "source": "let written = model.to_xml()?;"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 55922,
        "source": "rdocx_oxml::footnotes::CT_Footnotes::from_xml(bytes)?"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 55925,
        "source": "rdocx_oxml::footnotes::CT_Footnotes::from_xml(bytes)?"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 56621,
        "source": "self.document.to_xml()?"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 56897,
        "source": "crate::document::DocumentModel::unproved(CT_Document::from_xml(&changed)?);"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 56913,
        "source": "Arc::new(rdocx_oxml::footnotes::CT_Footnotes::from_xml(&changed)?);"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 56994,
        "source": "crate::document::DocumentModel::unproved(CT_Document::from_xml(doc_xml)?);"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 57069,
        "source": "self.footnotes = Arc::new(rdocx_oxml::footnotes::CT_Footnotes::from_xml(&xml)?);"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 57120,
        "source": "CT_HdrFtr::from_xml(xml).ok()"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 57166,
        "source": "crate::document::DocumentModel::unproved(CT_Document::from_xml(doc_xml)?);"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 57363,
        "source": "let mut parsed = CT_Document::from_xml(&wrapped)?;"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 58257,
        "source": "Ok(rdocx_oxml::document::CT_Document::from_xml(&projected)?.body)"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 58330,
        "source": "&& let Ok(hf) = CT_HdrFtr::from_xml(xml)"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 58351,
        "source": "&& let Ok(hf) = CT_HdrFtr::from_xml(xml)"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 58411,
        "source": "footnotes = rdocx_oxml::footnotes::CT_Footnotes::from_xml(xml).ok();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 58429,
        "source": "endnotes = rdocx_oxml::footnotes::CT_Footnotes::from_xml(xml).ok();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 59312,
        "source": ".to_xml()"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 59334,
        "source": ".and_then(|validated| validated.to_xml())"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 61556,
        "source": "let model = rdocx_oxml::comments::CT_Comments::from_xml(xml).unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 61864,
        "source": "let body_model = rdocx_oxml::document::CT_Document::from_xml(body).unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 61923,
        "source": "let model = rdocx_oxml::comments::CT_Comments::from_xml(xml).unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 62103,
        "source": "let comments = rdocx_oxml::comments::CT_Comments::from_xml("
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 62524,
        "source": "let comments = rdocx_oxml::comments::CT_Comments::from_xml("
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 62660,
        "source": "let temporary = rdocx_oxml::comments::CT_Comments::from_xml(&before).unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 62755,
        "source": "let model = rdocx_oxml::comments::CT_Comments::from_xml(xml).unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 62866,
        "source": "let temporary = rdocx_oxml::comments::CT_Comments::from_xml(before).unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 64242,
        "source": "let paragraph = CT_P::from_xml_fragment("
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 64970,
        "source": "let paragraph = CT_P::from_xml_fragment("
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 65599,
        "source": "let before = legacy.document.to_xml().unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 65616,
        "source": "assert_eq!(legacy.document.to_xml().unwrap(), before);"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 65644,
        "source": "let before = document.document.to_xml().unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 65696,
        "source": "assert_eq!(document.document.to_xml().unwrap(), before);"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 65769,
        "source": "let before = document.settings.as_deref().unwrap().to_xml().unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 65772,
        "source": "document.settings.as_deref().unwrap().to_xml().unwrap(),"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 65967,
        "source": "let before = document.document.to_xml().unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 66019,
        "source": "assert_eq!(document.document.to_xml().unwrap(), before);"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 66031,
        "source": "let before_xml = document.document.to_xml().unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 66043,
        "source": "assert_eq!(document.document.to_xml().unwrap(), before_xml);"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 66096,
        "source": "let expected = CT_Document::from_xml(&wrapped).unwrap_err();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 66101,
        "source": "let before_xml = document.document.to_xml().unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 66114,
        "source": "assert_eq!(document.document.to_xml().unwrap(), before_xml);"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 66374,
        "source": "opened.document.to_xml().unwrap(),"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 66375,
        "source": "ordinary.document.to_xml().unwrap()"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 66880,
        "source": "crate::document::DocumentModel::unproved(CT_Document::from_xml(source).unwrap());"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 67124,
        "source": "CT_Document::from_xml(xml.as_bytes()).unwrap(),"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 67260,
        "source": "invalid.to_xml().is_err(),"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 67619,
        "source": "retain_styles_root_attributes(source, &document.styles.to_xml().unwrap()).unwrap()"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 68216,
        "source": "let writer_error = Error::from(writer.styles.to_xml().unwrap_err()).to_string();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 68286,
        "source": "let xml = document.document.to_xml().expect(\"full bytes\");"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 68299,
        "source": "let xml = document.document.to_xml().expect(\"writer bytes\");"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 68395,
        "source": "let full = document.document.to_xml().map_err(Error::from).unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 68484,
        "source": "let oracle = document.document.to_xml().unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 68494,
        "source": "assert_eq!(warm_a, document.document.to_xml().unwrap());"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 68497,
        "source": "assert_eq!(warm_b, document.document.to_xml().unwrap());"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 68502,
        "source": "assert_eq!(sample_a, document.document.to_xml().unwrap());"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 68507,
        "source": "assert_eq!(sample_b, document.document.to_xml().unwrap());"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 68526,
        "source": "let field = CT_Document::from_xml(field.as_bytes())"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 68534,
        "source": "let tab = CT_Document::from_xml(tab.as_bytes())"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 68542,
        "source": "let mark = CT_Document::from_xml(mark.as_bytes())"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 68556,
        "source": "document.document.to_xml().unwrap()"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 68568,
        "source": "assert_eq!(again, document.document.to_xml().unwrap());"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 68579,
        "source": "document.document.to_xml().unwrap()"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 68609,
        "source": ".to_xml()"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 68643,
        "source": "let parsed = CT_Document::from_xml(&written).unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 68645,
        "source": "assert_eq!(written, document.document.to_xml().unwrap());"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 68661,
        "source": "assert_eq!(empty_xml, empty.document.to_xml().unwrap());"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 68670,
        "source": "document.document.body.content[0] = CT_Document::from_xml(field.as_bytes())"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 68699,
        "source": ".to_xml()"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 68713,
        "source": "CT_Document::from_xml(xml)"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 68714,
        "source": ".map(|parsed| parsed.to_xml().ok())"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 68804,
        "source": "let old_xml = document.document.to_xml().expect(\"old writer\");"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 68819,
        "source": "CT_Document::from_xml(&written).expect(\"old parser\");"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 69193,
        "source": "let parsed = CT_Document::from_xml(&xml).unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 69930,
        "source": "assert_eq!(first, document.document.to_xml().unwrap());"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 69951,
        "source": "assert_eq!(changed, document.document.to_xml().unwrap());"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 70051,
        "source": "document.document.to_xml().unwrap(),"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 70052,
        "source": "reference.document.to_xml().unwrap()"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 70119,
        "source": "assert_eq!(parsed, CT_Document::from_xml(&original).unwrap());"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 70193,
        "source": "document.document.to_xml().unwrap(),"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 70194,
        "source": "reference.document.to_xml().unwrap()"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 71000,
        "source": "let model = seed.document.to_xml().unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 71012,
        "source": "assert_eq!(borrowed.document.to_xml().unwrap(), model);"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 71024,
        "source": "assert_eq!(seed.document.to_xml().unwrap(), model);"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 71280,
        "source": "borrowed.document.to_xml().unwrap(),"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 71281,
        "source": "changed.0.document.to_xml().unwrap()"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 72499,
        "source": "let model = CT_Document::from_xml(raw.as_bytes()).unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 72786,
        "source": "let actual = CT_Document::from_xml(source.as_bytes()).unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 72797,
        "source": "let before = CT_Document::from_xml(format!(\"<w:document xmlns:w=\\\"{W_NS}\\\" probe=\\\"old\\\"><w:body><w:p><w:r><w:t>old</w:t></w:r></w:p><w:p><w:r><w:t>stable</w:t></w:r></w:p></w:body></w:document>\").as_bytes()).unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 72929,
        "source": "private_fallback.to_xml().unwrap(),"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 72930,
        "source": "private_model.to_xml().unwrap()"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 72937,
        "source": "let mut parsed = CT_Document::from_xml(source.as_bytes()).unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 73125,
        "source": "assert!(CT_Document::from_xml(&source).is_ok());"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 73135,
        "source": "assert!(CT_Document::from_xml(&alias).is_ok());"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 73199,
        "source": "CT_Document::from_xml(&source).unwrap()"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 73266,
        "source": "CT_Document::from_xml(&source).unwrap()"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 73833,
        "source": "let expected = document.document.to_xml().unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 73890,
        "source": "let expected = document.document.to_xml().unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 73906,
        "source": "let expected = document.document.to_xml().unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 73920,
        "source": "let expected = fresh.document.to_xml().unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 73937,
        "source": "let expected = document.document.to_xml().unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 73993,
        "source": "let expected = document.document.to_xml().unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 74039,
        "source": "let direct_xml = document.document.to_xml().unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 74226,
        "source": "let xml = candidate.document.to_xml()?;"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 74509,
        "source": "let xml = staged.document.to_xml().unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 74587,
        "source": "let writer: Error = document.document.to_xml().unwrap_err().into();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 74641,
        "source": "let source = document.document.to_xml().unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 74654,
        "source": "assert_eq!(document.document.to_xml().unwrap(), source);"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 74670,
        "source": "seed.document = DocumentModel::unproved(CT_Document::from_xml(xml.as_bytes()).unwrap());"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 74737,
        "source": "let xml = document.document.to_xml().unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 74801,
        "source": "assert_eq!(document.document.to_xml().unwrap(), xml);"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 74813,
        "source": "document.document = DocumentModel::unproved(CT_Document::from_xml(xml.as_bytes()).unwrap());"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 74915,
        "source": "DocumentModel::unproved(CT_Document::from_xml(xml.as_bytes()).unwrap());"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 75047,
        "source": "let old_xml = old.document.to_xml().unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 75048,
        "source": "let current_xml = current.document.to_xml().unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 75122,
        "source": "assert_eq!(old.document.to_xml().unwrap(), old_xml);"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 75123,
        "source": "assert_eq!(current.document.to_xml().unwrap(), current_xml);"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 75505,
        "source": "package.package_rels.to_xml().unwrap(),"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 75506,
        "source": "before.package_rels.to_xml().unwrap()"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 75627,
        "source": "document.document.to_xml().unwrap(),"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 75628,
        "source": "reopened.document.to_xml().unwrap(),"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 75732,
        "source": "let source_bytes = document.document.to_xml().unwrap().len();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 76190,
        "source": "reopened.document.to_xml().unwrap(),"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 76191,
        "source": "document.document.to_xml().unwrap()"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 76292,
        "source": "document.document.to_xml().unwrap(),"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 76293,
        "source": "reference.document.to_xml().unwrap()"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 76401,
        "source": "Some(&CT_Document::from_xml(source).unwrap())"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 76432,
        "source": "let old_model = document.document.to_xml().unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 76439,
        "source": "assert_eq!(document.document.to_xml().unwrap(), old_model);"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 76573,
        "source": "document.document.to_xml().unwrap(),"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 76574,
        "source": "reference.document.to_xml().unwrap()"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 76670,
        "source": "format!(\"{:?}\", CT_Document::from_xml(&expected).unwrap())"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 77028,
        "source": "document.document.to_xml().unwrap(),"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 77029,
        "source": "reference.document.to_xml().unwrap()"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 77080,
        "source": "let expected = CT_Document::from_xml(&source).unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 77121,
        "source": "let whole = CT_Document::from_xml(&source).unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 77135,
        "source": "assert_eq!(written, whole.to_xml().unwrap());"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 77147,
        "source": "let parsed = CT_Document::from_xml(xml.as_bytes()).unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 77148,
        "source": "let canonical = parsed.to_xml().unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 77149,
        "source": "let shell = CT_Document::from_xml(&canonical).unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 77216,
        "source": "CT_Document::from_xml(xml.as_bytes())"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 77298,
        "source": "let mut changed = live.document.to_xml().unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 77320,
        "source": "String::from_utf8(document.document.to_xml().unwrap())"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 77352,
        "source": "document.document.to_xml().unwrap(),"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 77353,
        "source": "reference.document.to_xml().unwrap()"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 77367,
        "source": "let before = document.document.to_xml().unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 77383,
        "source": "assert_eq!(document.document.to_xml().unwrap(), before);"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 77394,
        "source": "let expected = CT_Document::from_xml(&removed).unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 77470,
        "source": "actual.document.to_xml().unwrap(),"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 77471,
        "source": "reference.document.to_xml().unwrap(),"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 77511,
        "source": "assert_eq!(first, document.document.to_xml().unwrap());"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 77528,
        "source": "assert_eq!(changed, document.document.to_xml().unwrap());"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 77650,
        "source": "assert_eq!(renamed, document.document.to_xml().unwrap());"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 77884,
        "source": "let xml = document.document.to_xml()?;"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 78092,
        "source": "let xml = document.document.to_xml()?;"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 78462,
        "source": "let xml = document.document.to_xml().expect(\"multi root bytes\");"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 78505,
        "source": "let xml = document.document.to_xml().expect(\"split bytes\");"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 78549,
        "source": "let xml = document.document.to_xml().expect(\"large head bytes\");"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 78573,
        "source": "let xml = broken.document.to_xml().expect(\"broken bytes\");"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 78659,
        "source": "let controlled = CT_Document::from_xml("
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 78740,
        "source": "let before = document.document.to_xml().expect(\"before\");"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 78766,
        "source": "let after = document.document.to_xml().expect(\"after\");"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 78792,
        "source": "CT_Document::from_xml(alias.as_bytes()).expect(\"alias\"),"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 78799,
        "source": "CT_Document::from_xml(defaults.as_bytes()).expect(\"defaults\"),"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 78855,
        "source": "let xml = opened.document.to_xml().expect(\"carried xml\");"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 78869,
        "source": "let xml = opened.document.to_xml().expect(\"sample xml\");"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 78883,
        "source": "let xml = opened.document.to_xml().expect(\"sample xml\");"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 78904,
        "source": ".to_xml()"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 78917,
        "source": "let model = opened.document.to_xml().expect(\"model\");"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 78920,
        "source": "assert_eq!(reopened.document.to_xml().expect(\"reopened model\"), model);"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 78925,
        "source": "let xml = reopened.document.to_xml().expect(\"second xml\");"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 78984,
        "source": "let xml = match document.document.to_xml() {"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 79063,
        "source": ".to_xml()"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 79388,
        "source": "let before = document.document.to_xml().unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 79392,
        "source": "assert_eq!(document.document.to_xml().unwrap(), before);"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 79500,
        "source": "let xml = document.document.to_xml().unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 79541,
        "source": "CT_Document::from_xml(xml.as_bytes()).unwrap(),"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 79584,
        "source": "CT_Document::from_xml(xml.as_bytes()).unwrap(),"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 79802,
        "source": "let source_bytes = document.document.to_xml().unwrap().len();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 80070,
        "source": "let mut model = CT_Document::from_xml(source.as_bytes()).unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 80105,
        "source": "rdocx_oxml::comments::CT_Comments::from_xml(source.as_bytes()).unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 80114,
        "source": "rdocx_oxml::glossary::CT_GlossaryDocument::from_xml(source.as_bytes())"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 80206,
        "source": "run.to_xml(&mut writer).unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 80360,
        "source": "let serialized = String::from_utf8(twice.document.to_xml().unwrap()).unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 80622,
        "source": ".to_xml(&mut Writer::new(&mut output))"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 80682,
        "source": "properties.to_xml(&mut Writer::new(&mut output)).unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 81018,
        "source": "let typed = CT_Document::from_xml(xml.as_bytes()).unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 81057,
        "source": "let typed = CT_Document::from_xml(xml.as_bytes()).unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 81096,
        "source": "let typed = CT_Document::from_xml(xml.as_bytes()).unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 81184,
        "source": "CT_Document::from_xml(&changed)"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 81213,
        "source": "CT_Document::from_xml(xml.as_bytes())"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 81736,
        "source": "let parsed = CT_Document::from_xml(source.as_bytes()).unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 81746,
        "source": "let xml = document.document.to_xml().unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 81748,
        "source": "let reopened = CT_Document::from_xml(&xml).unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 81803,
        "source": "CT_P::from_xml_fragment_checked(snapshot.xml()).unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 81818,
        "source": "CT_Document::from_xml(raw).unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 82195,
        "source": ".to_xml()"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 82279,
        "source": ".to_xml()"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 82526,
        "source": "let mut source_owner = CT_P::from_xml_fragment_checked(&current).unwrap_or_else(|error| {"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 82775,
        "source": "let parsed = CT_P::from_xml_fragment_checked(unqualified.as_bytes()).unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 82984,
        "source": "let publication = document.document.to_xml().unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 83003,
        "source": "CT_Document::from_xml(&publication).is_ok(),"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 83006,
        "source": "let again = document.document.to_xml().unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 83016,
        "source": "let reopened_publication = reopened.document.to_xml().unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 83287,
        "source": "String::from_utf8(document.document.to_xml().unwrap())"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 84166,
        "source": "let numbering_before = document.numbering.as_deref().unwrap().to_xml().unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 84180,
        "source": "document.numbering.as_deref().unwrap().to_xml().unwrap(),"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 84292,
        "source": "let canonical = document.document.to_xml()?;"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 84590,
        "source": "restored.document.to_xml().unwrap()"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 85523,
        "source": ".set_part(&numbering_part, CT_Numbering::new().to_xml().unwrap());"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 85555,
        "source": "let paragraph = CT_P::from_xml_fragment(br#\"<w:p xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:fldSimple w:instr=\" DOCPROPERTY Title \"><w:ins w:id=\"41\" w:author=\"Prior\"><w:r><w:t>old</w:t></w:r></w:ins></w:fldSimple></w:p>\"#).unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 87701,
        "source": "let original_relationships = document.package.package_rels.to_xml().unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 87710,
        "source": "document.package.package_rels.to_xml().unwrap(),"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 87719,
        "source": "document.package.package_rels.to_xml().unwrap(),"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 87858,
        "source": "let revised = CT_P::from_xml_fragment(revision_xml.as_bytes()).unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 87876,
        "source": "let source_before = document.document.to_xml().unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 87983,
        "source": "assert_eq!(document.document.to_xml().unwrap(), source_before);"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 88497,
        "source": "CT_Document::from_xml(document_xml.as_bytes()).expect(\"document parses\"),"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 90362,
        "source": "let bytes = theme.to_xml().expect(\"serialize custom theme\");"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 91658,
        "source": "let refusing = CT_Document::from_xml(format!("
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 92009,
        "source": "expected.to_xml().unwrap()"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 93141,
        "source": ".to_xml(&mut quick_xml::Writer::new(&mut xml))"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 93177,
        "source": "let mut paragraph = CT_P::from_xml_fragment(source.as_bytes()).unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 93258,
        "source": "CT_Document::from_xml(source.as_bytes()).unwrap(),"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 93818,
        "source": "let before_xml = doc.document.to_xml().expect(\"serialize before render\");"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 93828,
        "source": "doc.document.to_xml().expect(\"serialize after rejection\"),"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 94161,
        "source": "let before_numbering = document.numbering.as_deref().unwrap().to_xml().unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 94167,
        "source": "paragraph.to_xml(&mut writer).unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 94206,
        "source": "document.numbering.as_deref().unwrap().to_xml().unwrap(),"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 94488,
        "source": "paragraph.to_xml(&mut Writer::new(&mut content)).unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 94959,
        "source": "field.document=crate::document::DocumentModel::unproved(CT_Document::from_xml(format!(r#\"<w:document xmlns:w=\"{WORD_NAMESPACE}\"><w:body><w:p><w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText> IF 1 = 1 </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r></w:p><w:p><w:r><w:t>{{% if include %}}</w:t></w:r></w:p><w:p><w:r><w:t>{{% endif %}}</w:t></w:r></w:p><w:p><w:r><w:fldChar w:fldCharType=\"end\"/></w:r></w:p></w:body></w:document>\"#).as_bytes()).unwrap());"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 95515,
        "source": "let before = document.document.to_xml().unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 95524,
        "source": "assert_eq!(document.document.to_xml().unwrap(), before);"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 95534,
        "source": "let before = document.document.to_xml().unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 95540,
        "source": "assert_eq!(document.document.to_xml().unwrap(), before);"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 95724,
        "source": "let mut control_document = CT_Document::from_xml(control_xml).unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 96041,
        "source": "let before = document.document.to_xml().unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 96048,
        "source": "assert_eq!(document.document.to_xml().unwrap(), before);"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 96057,
        "source": "let before = document.document.to_xml().unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 96064,
        "source": "assert_eq!(document.document.to_xml().unwrap(), before);"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 96086,
        "source": "let before = document.document.to_xml().unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 96093,
        "source": "assert_eq!(document.document.to_xml().unwrap(), before);"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 96106,
        "source": "let before = nested.document.to_xml().unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 96112,
        "source": "assert_eq!(nested.document.to_xml().unwrap(), before);"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 96124,
        "source": "let before = nested_scope.document.to_xml().unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 96132,
        "source": "assert_eq!(nested_scope.document.to_xml().unwrap(), before);"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 96140,
        "source": "crate::document::DocumentModel::unproved(CT_Document::from_xml(xml).unwrap());"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 96194,
        "source": "let mut parsed = CT_Document::from_xml(xml).unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 96238,
        "source": "let before = document.document.to_xml().unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 96241,
        "source": "assert_eq!(document.document.to_xml().unwrap(), before);"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 96259,
        "source": "let before = document.document.to_xml().unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 96266,
        "source": "assert_eq!(document.document.to_xml().unwrap(), before);"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 96392,
        "source": "later_header.to_xml_header().unwrap(),"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 96426,
        "source": "let before_document = document.document.to_xml().unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 96449,
        "source": "assert_eq!(document.document.to_xml().unwrap(), before_document);"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 97402,
        "source": "let document = CT_Document::from_xml(br#\"<w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:body><w:p><w:fldSimple w:instr=\" IF \"><w:ins w:id=\"4\" w:author=\"Ada\"><w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r><w:r><w:noBreakHyphen/></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r></w:ins></w:fldSimple></w:p></w:body></w:document>\"#).unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 97432,
        "source": "let before_model = document.document.to_xml().unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 97442,
        "source": "assert_eq!(document.document.to_xml().unwrap(), before_model);"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 97445,
        "source": "let edited_model = document.document.to_xml().unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 97451,
        "source": "assert_eq!(document.document.to_xml().unwrap(), edited_model);"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 97466,
        "source": "rdocx_oxml::document::CT_Document::from_xml(xml.as_bytes()).unwrap(),"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 97491,
        "source": "rdocx_oxml::document::CT_Document::from_xml(shifted.as_bytes())"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 97533,
        "source": "let before_model = document.document.to_xml().unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 97536,
        "source": "assert_eq!(document.document.to_xml().unwrap(), before_model);"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 97565,
        "source": "let before_model = document.document.to_xml().unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 97568,
        "source": "assert_eq!(document.document.to_xml().unwrap(), before_model);"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 97862,
        "source": "let before_model = document.document.to_xml().unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 97871,
        "source": "assert_eq!(document.document.to_xml().unwrap(), before_model, \"{label}\");"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 97940,
        "source": "let before_model = document.document.to_xml().unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 97959,
        "source": "assert_eq!(document.document.to_xml().unwrap(), before_model);"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 97990,
        "source": "let before_model = document.document.to_xml().unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 97999,
        "source": "assert_eq!(document.document.to_xml().unwrap(), before_model);"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 98070,
        "source": "break CT_P::from_xml(&mut reader).unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 98662,
        "source": "let xml = String::from_utf8(relationships.to_xml().unwrap()).unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 100101,
        "source": "let before = numbering.to_xml().unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 100115,
        "source": "let after = document.numbering.as_deref().unwrap().to_xml().unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 100597,
        "source": "let remapped = CT_Numbering::from_xml(&remapped.to_xml().unwrap()).unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 101108,
        "source": ".to_xml()"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 101118,
        "source": "let parsed = CT_Document::from_xml(&old);"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 101223,
        "source": "let old = document.document.to_xml().expect(\"closed parent writes\");"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 101228,
        "source": "CT_Document::from_xml(&old).expect(\"closed parent parses\");"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 101779,
        "source": "let plain_paths = CT_P::from_xml_fragment(&plain)"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 101792,
        "source": "let complex_paths = CT_P::from_xml_fragment(&complex)"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 101887,
        "source": "let parsed = CT_P::from_xml_fragment(&expected).unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 102110,
        "source": "CT_P::from_xml_fragment(&document.direct_body_paragraph_xml(20).unwrap().unwrap())"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 102490,
        "source": "assert!(rdocx_oxml::text::CT_P::from_xml_fragment_checked(xml).is_err());"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 102541,
        "source": "document.document.to_xml().ok(),"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 102542,
        "source": "full.document.to_xml().ok(),"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 102605,
        "source": ".to_xml()"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 102609,
        "source": ".to_xml()"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 103425,
        "source": "let baseline = document.document.to_xml().unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 103438,
        "source": "let current = document.document.to_xml().unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 103599,
        "source": "CT_P::from_xml_fragment(replacement_xml.as_bytes()).unwrap(),"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 103699,
        "source": "let expected = CT_P::from_xml_fragment(&xml).unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 103779,
        "source": "let expected = CT_P::from_xml_fragment(&xml).unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 104088,
        "source": "let expected = CT_P::from_xml_fragment(xml).unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 104098,
        "source": "CT_P::from_xml_fragment(&bad).map_err(|error| Error::from(error).to_string());"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 104156,
        "source": "let expected_unknown = CT_P::from_xml_fragment(&unknown_entity)"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 104170,
        "source": "let expected = CT_P::from_xml_fragment(xml).unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 104304,
        "source": "let private = CT_P::from_xml_fragment(&private_xml).unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 104368,
        "source": "let scopes = document_namespace_scopes(&document.document.to_xml().unwrap()).unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 104438,
        "source": "CT_P::from_xml_fragment(xml).unwrap()"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 104466,
        "source": "CT_P::from_xml_fragment(xml).unwrap()"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 104538,
        "source": "let expected = CT_P::from_xml_fragment(changed.as_bytes())"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 104698,
        "source": "let expected = CT_P::from_xml_fragment(&xml).unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 104755,
        "source": "assert_eq!(CT_Document::from_xml(&bytes).unwrap().body.content.len(), 2);"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 105122,
        "source": "let parsed = CT_Document::from_xml(xml.as_bytes()).unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 105236,
        "source": "let parsed = CT_Document::from_xml(xml.as_bytes()).unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 105330,
        "source": "let template_document = CT_Document::from_xml(template_xml.as_bytes()).unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 105345,
        "source": "assert!(document.document.to_xml().is_err());"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 105482,
        "source": "reopened.document.to_xml().unwrap(),"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 105483,
        "source": "document.document.to_xml().unwrap()"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 105597,
        "source": "let model_before = subject.document.to_xml().unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 105634,
        "source": "assert_eq!(subject.document.to_xml().unwrap(), model_before);"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 105824,
        "source": ".to_xml()"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 105954,
        "source": "let control_document = CT_Document::from_xml(control_xml.as_bytes()).unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 105975,
        "source": "let table_document = CT_Document::from_xml(table_xml.as_bytes()).unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 105991,
        "source": "assert!(left.document.to_xml().is_err());"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 105992,
        "source": "assert!(right.document.to_xml().is_err());"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 106141,
        "source": "assert!(rdocx_oxml::comments::CT_Comments::from_xml(rejected).is_err());"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 106169,
        "source": "CT_Document::from_xml(xml.as_bytes()).unwrap(),"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 106400,
        "source": "let source = document.document.to_xml().unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 106479,
        "source": "let reference = CT_Document::from_xml(xml.as_bytes()).unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 106482,
        "source": "let first = CT_Document::from_xml(xml.as_bytes()).unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 106483,
        "source": "let second = (copies == 2).then(|| CT_Document::from_xml(xml.as_bytes()).unwrap());"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 106502,
        "source": "let expected = CT_Document::from_xml(malformed).unwrap_err().to_string();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 106504,
        "source": "let actual = CT_Document::from_xml(malformed);"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 106510,
        "source": "let styles = rdocx_oxml::styles::CT_Styles::new().to_xml().unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 107344,
        "source": "appended.to_xml(&mut ordinary).unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 107539,
        "source": "assert_eq!(invalid.to_xml().unwrap_err().to_string(), required);"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 107592,
        "source": "assert_eq!(parsed.to_xml().unwrap_err().to_string(), required);"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 108275,
        "source": "history_package.package_rels.to_xml().unwrap(),"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 108276,
        "source": "direct_package.package_rels.to_xml().unwrap()"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 108282,
        "source": ".map(|(owner, relationships)| (owner.clone(), relationships.to_xml().unwrap()))"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 109152,
        "source": "CT_Document::from_xml(xml.as_bytes()).unwrap(),"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 109210,
        "source": "std::str::from_utf8(&current.document.to_xml().unwrap())"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 109249,
        "source": "preserved.document = crate::document::DocumentModel::unproved(CT_Document::from_xml(format!(r#\"<w:document xmlns:w=\"{}\"><w:body><w:p>{unsupported}</w:p></w:body></w:document>\"#, rdocx_oxml::namespace::W_NS).as_bytes()).unwrap());"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 109265,
        "source": "CT_Document::from_xml(xml).expect(\"document parses\"),"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 109294,
        "source": "CT_Document::from_xml(xml).expect(\"document parses\"),"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 109707,
        "source": "let before = table.to_xml().unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 109712,
        "source": "document.font_table.as_deref().unwrap().to_xml().unwrap(),"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 109736,
        "source": "document.font_table.as_deref().unwrap().to_xml().unwrap(),"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 109771,
        "source": "document.font_table.as_deref().unwrap().to_xml().unwrap(),"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 110150,
        "source": "let raw = document.settings.as_deref().unwrap().to_xml().unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 110330,
        "source": "let canonical = document.document.to_xml().unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 110583,
        "source": "let source = document.document.to_xml().unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 110597,
        "source": "assert_eq!(document.document.to_xml().unwrap(), source);"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 112185,
        "source": "let before = document.document.to_xml().unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 112192,
        "source": "assert_eq!(document.document.to_xml().unwrap(), before);"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 112201,
        "source": "let original = document.document.to_xml().unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 112210,
        "source": "assert_eq!(document.document.to_xml().unwrap(), original);"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 112219,
        "source": "let original = document.document.to_xml().unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 112225,
        "source": "assert_eq!(document.document.to_xml().unwrap(), original);"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 113024,
        "source": "let frozen = CT_Document::from_xml(canonical.as_bytes()).unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 113109,
        "source": "crate::document::DocumentModel::unproved(CT_Document::from_xml(xml.as_bytes()).unwrap());"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 113139,
        "source": "let xml = String::from_utf8(current.document.to_xml().unwrap()).unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 113236,
        "source": "expected.to_xml_endnotes()"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 113238,
        "source": "expected.to_xml_footnotes()"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 113310,
        "source": "rdocx_oxml::footnotes::CT_Footnotes::from_xml(old.as_bytes()).unwrap(),"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 113945,
        "source": "crate::document::DocumentModel::unproved(CT_Document::from_xml(xml.as_bytes()).unwrap());"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 114063,
        "source": "crate::document::DocumentModel::unproved(CT_Document::from_xml(xml.as_bytes()).unwrap());"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 114155,
        "source": "rdocx_oxml::comments::CT_Comments::from_xml(xml.as_bytes()).unwrap(),"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 114307,
        "source": "let ordinary_bytes = loaded.comments.as_deref().unwrap().to_xml().unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 114410,
        "source": "let expected = ordinary.to_xml().unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 114812,
        "source": "let replacement = CT_P::from_xml_fragment("
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 115572,
        "source": "let actual = CT_Document::from_xml(&xml).unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 115575,
        "source": "let frame = CT_Document::from_xml(&shell).unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 115685,
        "source": "CT_Document::from_xml(&replayed).unwrap(),"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 115686,
        "source": "CT_Document::from_xml(xml.as_bytes()).unwrap()"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 115784,
        "source": "CT_Document::from_xml(&replayed).unwrap(),"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 115785,
        "source": "CT_Document::from_xml(PLAIN).unwrap()"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 117038,
        "source": "document.document = DocumentModel::unproved(CT_Document::from_xml(xml.as_bytes()).unwrap());"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 117179,
        "source": "let held_xml = held.document.to_xml().unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 117210,
        "source": "held.document.to_xml().unwrap(),"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 117227,
        "source": "let xml = current.document.to_xml().unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 117234,
        "source": "assert_eq!(current.document.to_xml().unwrap(), xml);"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 117272,
        "source": "let xml = current.document.to_xml().unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 117286,
        "source": "assert_eq!(current.document.to_xml().unwrap(), xml);"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 117291,
        "source": "assert_eq!(held.document.to_xml().unwrap(), xml);"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 117426,
        "source": "let before = current.document.to_xml().unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 117449,
        "source": "assert_eq!(current.document.to_xml().unwrap(), before);"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 117812,
        "source": "let before_model = document.document.to_xml().unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 117854,
        "source": "assert_eq!(document.document.to_xml().unwrap(), before_model);"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 117986,
        "source": "rdocx_oxml::footnotes::CT_Footnotes::from_xml(final_xml.as_bytes()).unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 118462,
        "source": "let model = CT_Document::from_xml(source.as_bytes()).unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 118463,
        "source": "let raw = model.to_xml().unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 118471,
        "source": "let masked_raw = masked.to_xml().unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 118693,
        "source": "let model = CT_Document::from_xml(source.as_bytes()).unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 118694,
        "source": "let raw = model.to_xml().unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 118742,
        "source": "let duplicate_model = CT_Document::from_xml(duplicate_source.as_bytes()).unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 118751,
        "source": "relationship_query_source_contexts(&duplicate_model.to_xml().unwrap(), &duplicate_owners)"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 118761,
        "source": "relationship_query_source_contexts(&duplicate_current.to_xml().unwrap(), &owners).is_err(),"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 118765,
        "source": "let two = CT_Document::from_xml(two_source.as_bytes()).unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 118766,
        "source": "let two_raw = two.to_xml().unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 118783,
        "source": "&masked.to_xml().unwrap(),"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 118804,
        "source": "let plain = CT_Document::from_xml(plain_source.as_bytes())"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 118806,
        "source": ".to_xml()"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 119376,
        "source": "let model = CT_Document::from_xml(source.as_bytes()).unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 119377,
        "source": "let raw = model.to_xml().unwrap();"
      },
      {
        "path": "crates/rdocx/src/document.rs",
        "line": 119383,
        "source": "let masked_raw = masked.to_xml().unwrap();"
      },
      {
        "path": "crates/rdocx/src/field.rs",
        "line": 3078,
        "source": "let xml = input.document.to_xml()?;"
      },
      {
        "path": "crates/rdocx/src/field.rs",
        "line": 3730,
        "source": "CT_Document::from_xml(&converted)?;"
      },
      {
        "path": "crates/rdocx/src/field.rs",
        "line": 3951,
        "source": "CT_Document::from_xml(&renamed_xml)?;"
      },
      {
        "path": "crates/rdocx/src/field.rs",
        "line": 4001,
        "source": "CT_Document::from_xml(&provisional_xml)?;"
      },
      {
        "path": "crates/rdocx/src/field.rs",
        "line": 4109,
        "source": "CT_Document::from_xml(&staged_xml)?;"
      },
      {
        "path": "crates/rdocx/src/field.rs",
        "line": 4159,
        "source": "CT_Document::from_xml(&final_xml)?;"
      },
      {
        "path": "crates/rdocx/src/field.rs",
        "line": 4276,
        "source": "crate::document::DocumentModel::unproved(CT_Document::from_xml(&canonical)?);"
      },
      {
        "path": "crates/rdocx/src/field.rs",
        "line": 4538,
        "source": "CT_HdrFtr::from_xml(&xml)?;"
      },
      {
        "path": "crates/rdocx/src/field.rs",
        "line": 4541,
        "source": "CT_Footnotes::from_xml(&xml)?;"
      },
      {
        "path": "crates/rdocx/src/field.rs",
        "line": 4544,
        "source": "CT_Comments::from_xml(&xml)?;"
      },
      {
        "path": "crates/rdocx/src/field.rs",
        "line": 4547,
        "source": "CT_Document::from_xml(&xml)?;"
      },
      {
        "path": "crates/rdocx/src/field.rs",
        "line": 4565,
        "source": "self.footnotes = Arc::new(CT_Footnotes::from_xml(&xml)?);"
      },
      {
        "path": "crates/rdocx/src/field.rs",
        "line": 4569,
        "source": "self.comments = Some(Arc::new(CT_Comments::from_xml(&xml)?));"
      },
      {
        "path": "crates/rdocx/src/field.rs",
        "line": 5008,
        "source": ".map(|settings| inspect_merge_xml(&settings.to_xml()?))"
      },
      {
        "path": "crates/rdocx/src/field.rs",
        "line": 5135,
        "source": "let inspection = inspect_merge_xml(&settings.to_xml()?)?;"
      },
      {
        "path": "crates/rdocx/src/field.rs",
        "line": 5223,
        "source": "let graph = inspect_merge_xml(&settings.to_xml()?)?.graph;"
      },
      {
        "path": "crates/rdocx/src/field.rs",
        "line": 6061,
        "source": "fragment_xml = fragment.document.to_xml()?;"
      },
      {
        "path": "crates/rdocx/src/field.rs",
        "line": 6120,
        "source": "fragment.document.to_xml()?"
      },
      {
        "path": "crates/rdocx/src/field.rs",
        "line": 6394,
        "source": "CT_Footnotes::from_xml(bytes)?"
      },
      {
        "path": "crates/rdocx/src/field.rs",
        "line": 6397,
        "source": "CT_Footnotes::from_xml(document.package.get_part(&destination_note_part).ok_or_else(|| Error::Other(format!(\"document fragment destination note part {destination_note_part} is missing\")))?)?"
      },
      {
        "path": "crates/rdocx/src/field.rs",
        "line": 6414,
        "source": "CT_Footnotes::from_xml(source_bytes)?"
      },
      {
        "path": "crates/rdocx/src/field.rs",
        "line": 6525,
        "source": "*comments = CT_Comments::from_xml(&patch_fragment_note_ids("
      },
      {
        "path": "crates/rdocx/src/field.rs",
        "line": 6526,
        "source": "&comments.to_xml()?,"
      },
      {
        "path": "crates/rdocx/src/field.rs",
        "line": 6872,
        "source": "let comments_xml = comments.to_xml()?;"
      },
      {
        "path": "crates/rdocx/src/field.rs",
        "line": 6874,
        "source": "*comments = CT_Comments::from_xml(&replace_fragment_store_id("
      },
      {
        "path": "crates/rdocx/src/field.rs",
        "line": 6921,
        "source": "crate::document::DocumentModel::unproved(CT_Document::from_xml(&fragment_xml)?)"
      },
      {
        "path": "crates/rdocx/src/field.rs",
        "line": 7005,
        "source": "Ok(CT_Comments::from_xml(&freshen_fragment_marker_ids("
      },
      {
        "path": "crates/rdocx/src/field.rs",
        "line": 7055,
        "source": "(fragment.document.to_xml()?, None)"
      },
      {
        "path": "crates/rdocx/src/field.rs",
        "line": 7075,
        "source": "crate::document::DocumentModel::unproved(CT_Document::from_xml(&updated)?)"
      },
      {
        "path": "crates/rdocx/src/field.rs",
        "line": 7114,
        "source": "crate::document::DocumentModel::unproved(CT_Document::from_xml(&fragment_xml)?)"
      },
      {
        "path": "crates/rdocx/src/field.rs",
        "line": 7150,
        "source": "let mut xml = selected.to_xml()?;"
      },
      {
        "path": "crates/rdocx/src/field.rs",
        "line": 7165,
        "source": "*comment = CT_Comments::from_xml(&xml)?.comments.remove(0);"
      },
      {
        "path": "crates/rdocx/src/field.rs",
        "line": 7358,
        "source": "word_value_attributes(&retained_styles.to_xml()?, &[b\"numId\"])?"
      },
      {
        "path": "crates/rdocx/src/field.rs",
        "line": 7376,
        "source": "&retained_numbering.to_xml()?,"
      },
      {
        "path": "crates/rdocx/src/field.rs",
        "line": 7439,
        "source": "style.to_xml(&mut writer)?;"
      },
      {
        "path": "crates/rdocx/src/field.rs",
        "line": 7664,
        "source": "let mut xml = numbering.to_xml()?;"
      },
      {
        "path": "crates/rdocx/src/field.rs",
        "line": 7733,
        "source": "let mut xml = comments.to_xml()?;"
      },
      {
        "path": "crates/rdocx/src/field.rs",
        "line": 7739,
        "source": "*comments = CT_Comments::from_xml(&xml)?;"
      },
      {
        "path": "crates/rdocx/src/field.rs",
        "line": 7756,
        "source": ".set_part(&styles_part, fragment.styles.to_xml()?);"
      },
      {
        "path": "crates/rdocx/src/field.rs",
        "line": 7775,
        "source": ".set_part(&numbering_part, numbering.to_xml()?);"
      },
      {
        "path": "crates/rdocx/src/field.rs",
        "line": 7815,
        "source": "let xml = occurrence.document.to_xml()?;"
      },
      {
        "path": "crates/rdocx/src/field.rs",
        "line": 7921,
        "source": "let xml = occurrence.document.to_xml()?;"
      },
      {
        "path": "crates/rdocx/src/field.rs",
        "line": 7960,
        "source": "comment_entries = Some(rich_companion_entries(&all.to_xml()?)?);"
      },
      {
        "path": "crates/rdocx/src/field.rs",
        "line": 8045,
        "source": "let xml = selected.to_xml()?;"
      },
      {
        "path": "crates/rdocx/src/field.rs",
        "line": 8053,
        "source": "let patched = CT_Comments::from_xml(&patched)?;"
      },
      {
        "path": "crates/rdocx/src/field.rs",
        "line": 10142,
        "source": "let Ok(document) = CT_Document::from_xml(&candidate) else {"
      },
      {
        "path": "crates/rdocx/src/field.rs",
        "line": 10850,
        "source": "CT_P::from_xml_fragment(&paragraph)?;"
      },
      {
        "path": "crates/rdocx/src/field.rs",
        "line": 11979,
        "source": "return Ok(CT_P::from_xml(&mut reader)?);"
      },
      {
        "path": "crates/rdocx/src/field.rs",
        "line": 11991,
        "source": "CT_P::from_xml_fragment(&source)?;"
      },
      {
        "path": "crates/rdocx/src/field.rs",
        "line": 16436,
        "source": "let xml = document.document.to_xml()?;"
      },
      {
        "path": "crates/rdocx/src/field.rs",
        "line": 16695,
        "source": "let xml = document.document.to_xml()?;"
      },
      {
        "path": "crates/rdocx/src/field.rs",
        "line": 16744,
        "source": "count(body_identity_values(&document.document.to_xml()?)?);"
      },
      {
        "path": "crates/rdocx/src/field.rs",
        "line": 16843,
        "source": "remap_fragment_xml_identities(&document.document.to_xml()?, identifiers, state, true)?;"
      },
      {
        "path": "crates/rdocx/src/field.rs",
        "line": 16844,
        "source": "document.document = crate::document::DocumentModel::unproved(CT_Document::from_xml(&updated)?);"
      },
      {
        "path": "crates/rdocx/src/field.rs",
        "line": 19072,
        "source": "let notes = CT_Footnotes::from_xml("
      },
      {
        "path": "crates/rdocx/src/field.rs",
        "line": 19570,
        "source": "let paragraph = CT_P::from_xml_fragment(&xml)?;"
      },
      {
        "path": "crates/rdocx/src/field.rs",
        "line": 21561,
        "source": "CT_P::from_xml_fragment(xml)?,"
      },
      {
        "path": "crates/rdocx/src/field.rs",
        "line": 24548,
        "source": "Ok(inspect_merge_xml(&settings.to_xml()?)?.graph.recipient_id)"
      },
      {
        "path": "crates/rdocx/src/field.rs",
        "line": 24759,
        "source": ".to_xml()?;"
      },
      {
        "path": "crates/rdocx/src/field.rs",
        "line": 24923,
        "source": ".to_xml()?;"
      },
      {
        "path": "crates/rdocx/src/field.rs",
        "line": 26177,
        "source": "let fresh = document.document.to_xml()?;"
      },
      {
        "path": "crates/rdocx/src/field.rs",
        "line": 27678,
        "source": "let document = rdocx_oxml::document::CT_Document::from_xml(xml.as_bytes()).unwrap();"
      },
      {
        "path": "crates/rdocx/src/field.rs",
        "line": 27868,
        "source": "let document = CT_Document::from_xml(xml.as_bytes()).unwrap();"
      },
      {
        "path": "crates/rdocx/src/field.rs",
        "line": 28350,
        "source": "let model_a = CT_Document::from_xml(a.as_bytes()).unwrap();"
      },
      {
        "path": "crates/rdocx/src/field.rs",
        "line": 28351,
        "source": "let model_b = CT_Document::from_xml(b.as_bytes()).unwrap();"
      },
      {
        "path": "crates/rdocx/src/field.rs",
        "line": 30719,
        "source": "let document = CT_Document::from_xml(xml.as_bytes()).unwrap();"
      },
      {
        "path": "crates/rdocx/src/field.rs",
        "line": 31387,
        "source": "let parsed = CT_Document::from_xml(&xml).unwrap();"
      },
      {
        "path": "crates/rdocx/src/field.rs",
        "line": 32772,
        "source": "rdocx_oxml::footnotes::CT_Footnotes::from_xml(owner_bytes).unwrap();"
      },
      {
        "path": "crates/rdocx/src/field.rs",
        "line": 32792,
        "source": "let definitions = CT_Comments::from_xml(owner_bytes).unwrap();"
      },
      {
        "path": "crates/rdocx/src/field.rs",
        "line": 33935,
        "source": "CT_Document::from_xml(xml.as_bytes())"
      },
      {
        "path": "crates/rdocx/src/field.rs",
        "line": 34451,
        "source": "CT_Document::from_xml(xml)"
      },
      {
        "path": "crates/rdocx/src/field.rs",
        "line": 35322,
        "source": "CT_Document::from_xml("
      },
      {
        "path": "crates/rdocx/src/field.rs",
        "line": 35349,
        "source": "document.document = crate::document::DocumentModel::unproved(CT_Document::from_xml(format!(r#\"<w:document xmlns:w=\"{W_NS}\"><w:body><w:p><w:pPr><w:outlineLvl w:val=\"0\"/></w:pPr>{}</w:p><w:p><w:pPr><w:outlineLvl w:val=\"0\"/></w:pPr><w:r><w:t>REAL</w:t></w:r></w:p></w:body></w:document>\"#, owner.repeat(OWNERS)).as_bytes()).unwrap());"
      },
      {
        "path": "crates/rdocx/src/field.rs",
        "line": 35423,
        "source": "let before = source.styles.to_xml().unwrap();"
      },
      {
        "path": "crates/rdocx/src/field.rs",
        "line": 35436,
        "source": "assert_eq!(source.styles.to_xml().unwrap(), before);"
      },
      {
        "path": "crates/rdocx/src/field.rs",
        "line": 35457,
        "source": "let xml = String::from_utf8(changed.styles.to_xml().unwrap()).unwrap();"
      },
      {
        "path": "crates/rdocx/src/field.rs",
        "line": 35567,
        "source": "break CT_P::from_xml(&mut reader).unwrap();"
      },
      {
        "path": "crates/rdocx/src/field.rs",
        "line": 35611,
        "source": "let public = document.document.to_xml().unwrap();"
      },
      {
        "path": "crates/rdocx/src/field.rs",
        "line": 35677,
        "source": "let public = document.document.to_xml().unwrap();"
      },
      {
        "path": "crates/rdocx/src/field.rs",
        "line": 37252,
        "source": "let table_paragraph = CT_P::from_xml(&mut reader).unwrap();"
      },
      {
        "path": "crates/rdocx/src/field.rs",
        "line": 38134,
        "source": "let mut parsed = CT_Document::from_xml(&xml)?;"
      },
      {
        "path": "crates/rdocx/src/field.rs",
        "line": 39256,
        "source": "paragraph.to_xml(&mut writer)?;"
      },
      {
        "path": "crates/rdocx/src/field.rs",
        "line": 39703,
        "source": "let paragraph = CT_P::from_xml_fragment(&fragment)?;"
      },
      {
        "path": "crates/rdocx/src/field.rs",
        "line": 40685,
        "source": ".to_xml(&mut writer)?;"
      },
      {
        "path": "crates/rdocx/src/field.rs",
        "line": 40774,
        "source": "run.to_xml(&mut writer)?;"
      },
      {
        "path": "crates/rdocx/src/field.rs",
        "line": 40785,
        "source": "paragraph.to_xml(&mut writer)?;"
      },
      {
        "path": "crates/rdocx/src/field.rs",
        "line": 40788,
        "source": "table.to_xml(&mut writer)?;"
      },
      {
        "path": "crates/rdocx/src/field.rs",
        "line": 40867,
        "source": "let previous = CT_P::from_xml_fragment(&paragraph)?;"
      },
      {
        "path": "crates/rdocx/src/field.rs",
        "line": 40889,
        "source": "run.to_xml(&mut writer)?;"
      },
      {
        "path": "crates/rdocx/src/template.rs",
        "line": 1113,
        "source": "let paragraph = CT_P::from_xml_fragment(&closed)?;"
      },
      {
        "path": "crates/rdocx/src/template.rs",
        "line": 1515,
        "source": "CT_P::from_xml_fragment(&closed)?"
      },
      {
        "path": "crates/rdocx/src/template.rs",
        "line": 1629,
        "source": "paragraph.to_xml(&mut writer)?;"
      },
      {
        "path": "crates/rdocx/src/template.rs",
        "line": 1634,
        "source": "CT_P::from_xml_fragment_checked(&closed)?;"
      },
      {
        "path": "crates/rdocx/src/template.rs",
        "line": 1901,
        "source": "let mut paragraph = CT_P::from_xml_fragment(&closed)?;"
      },
      {
        "path": "crates/rdocx/src/template.rs",
        "line": 1920,
        "source": "paragraph.to_xml(&mut writer)?;"
      },
      {
        "path": "crates/rdocx/src/template.rs",
        "line": 4846,
        "source": "let paragraph = CT_P::from_xml_fragment(xml.as_bytes()).unwrap();"
      },
      {
        "path": "crates/rdocx/src/template.rs",
        "line": 5139,
        "source": "candidate.document.to_xml().unwrap().as_slice()"
      },
      {
        "path": "crates/rdocx/src/template.rs",
        "line": 5252,
        "source": "CT_P::from_xml_fragment(xml.as_bytes()).unwrap(),"
      },
      {
        "path": "crates/rdocx/src/template.rs",
        "line": 5284,
        "source": "let paragraph = CT_P::from_xml_fragment("
      },
      {
        "path": "crates/rdocx/src/template.rs",
        "line": 5292,
        "source": "let held_model = document.document.to_xml().unwrap();"
      },
      {
        "path": "crates/rdocx/src/template.rs",
        "line": 5321,
        "source": "assert_eq!(document.document.to_xml().unwrap(), held_model);"
      },
      {
        "path": "crates/rdocx/src/template.rs",
        "line": 5382,
        "source": "assert_eq!(source.as_bytes(), candidate.document.to_xml().unwrap());"
      },
      {
        "path": "crates/rdocx/src/template.rs",
        "line": 5497,
        "source": "current.footnotes.to_xml_footnotes().unwrap()"
      },
      {
        "path": "crates/rdocx/src/template.rs",
        "line": 5663,
        "source": "rdocx_oxml::document::CT_Document::from_xml(xml.as_bytes()).unwrap(),"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 1196,
        "source": "section.to_xml(&mut writer).ok()?;"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 3927,
        "source": "let mut identity = document.to_xml().ok()?;"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 8072,
        "source": "let Ok(document) = CT_Document::from_xml(&document_xml) else {"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 16728,
        "source": "HeaderFooterStoryKind::Header => part.to_xml_header(),"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 16729,
        "source": "HeaderFooterStoryKind::Footer => part.to_xml_footer(),"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 18968,
        "source": "let document = rdocx_oxml::document::CT_Document::from_xml(xml.as_bytes()).unwrap();"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 18997,
        "source": "let original_xml = input.document.to_xml().unwrap();"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 19125,
        "source": "assert_eq!(input.document.to_xml().unwrap(), original_xml);"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 19150,
        "source": "let wrapping_xml = input.document.to_xml().unwrap();"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 19193,
        "source": "assert_eq!(input.document.to_xml().unwrap(), wrapping_xml);"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 19202,
        "source": "assert_eq!(input.document.to_xml().unwrap(), original_xml);"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 19698,
        "source": "field.document = rdocx_oxml::CT_Document::from_xml(xml).unwrap();"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 20843,
        "source": "input.document = CT_Document::from_xml(br#\"<w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:body><w:p><w:del w:id=\"0\" w:author=\"A\"><w:fldSimple w:instr=\"SEQ Figure\"><w:r><w:delText>DELETED-OLD</w:delText></w:r></w:fldSimple></w:del><w:ins w:id=\"1\" w:author=\"A\"><w:fldSimple w:instr=\"SEQ Figure\"><w:r><w:t>REVISION-OLD</w:t></w:r></w:fldSimple></w:ins><w:fldSimple w:instr=\"SEQ Figure\"><w:r><w:t>REGISTERED-OLD</w:t></w:r></w:fldSimple></w:p></w:body></w:document>\"#).unwrap();"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 20844,
        "source": "let original_xml = input.document.to_xml().unwrap();"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 20860,
        "source": "assert_eq!(input.document.to_xml().unwrap(), original_xml);"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 21070,
        "source": "input.document = CT_Document::from_xml(br#\"<w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:body>"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 21206,
        "source": "input.document = CT_Document::from_xml(xml).unwrap();"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 21480,
        "source": "let document = rdocx_oxml::CT_Document::from_xml(xml).unwrap();"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 21536,
        "source": "let document = rdocx_oxml::CT_Document::from_xml(xml).expect(\"revision document parses\");"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 21560,
        "source": "let document = rdocx_oxml::CT_Document::from_xml(xml).expect(\"control document parses\");"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 21591,
        "source": "let document = rdocx_oxml::CT_Document::from_xml(xml).expect(\"section document parses\");"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 21627,
        "source": "let document = rdocx_oxml::CT_Document::from_xml(xml.as_bytes())"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 21656,
        "source": "input.document = rdocx_oxml::CT_Document::from_xml(xml).expect(\"field document parses\");"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 21669,
        "source": "let document = rdocx_oxml::CT_Document::from_xml(xml).expect(\"revision document parses\");"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 21688,
        "source": "let document = rdocx_oxml::CT_Document::from_xml(xml).expect(\"document parses\");"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 21710,
        "source": "let document = rdocx_oxml::CT_Document::from_xml(xml).expect(\"revision document parses\");"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 21767,
        "source": "let document = rdocx_oxml::CT_Document::from_xml(xml).expect(\"revision document parses\");"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 21782,
        "source": "let document = rdocx_oxml::CT_Document::from_xml(xml).expect(\"document parses\");"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 21828,
        "source": "let document = rdocx_oxml::CT_Document::from_xml(xml).expect(\"document parses\");"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 21867,
        "source": "let document = rdocx_oxml::CT_Document::from_xml(xml).expect(\"document parses\");"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 21896,
        "source": "let document = rdocx_oxml::CT_Document::from_xml(xml).expect(\"document parses\");"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 21920,
        "source": "let document = rdocx_oxml::CT_Document::from_xml(xml).expect(\"revision document parses\");"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 21933,
        "source": "rdocx_oxml::CT_Document::from_xml(xml).expect(\"revision document parses\");"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 21940,
        "source": "let serialized = String::from_utf8(document.to_xml().expect(\"document serializes\"))"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 21973,
        "source": "rdocx_oxml::CT_Document::from_xml(xml).expect(\"revision document parses\");"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 21992,
        "source": "let document = rdocx_oxml::CT_Document::from_xml(xml).expect(\"revision document parses\");"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 22019,
        "source": "let document = rdocx_oxml::CT_Document::from_xml(xml).expect(\"revision document parses\");"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 22054,
        "source": "let document = rdocx_oxml::CT_Document::from_xml(xml).expect(\"revision document parses\");"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 22161,
        "source": "rdocx_oxml::CT_Document::from_xml(xml.as_bytes()).expect(\"revision document parses\");"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 22254,
        "source": "let document = rdocx_oxml::CT_Document::from_xml(xml.as_bytes())"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 22287,
        "source": "let document = rdocx_oxml::CT_Document::from_xml(xml)"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 22334,
        "source": "let header = CT_HdrFtr::from_xml("
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 22351,
        "source": "let changed_note = rdocx_oxml::CT_Document::from_xml("
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 22392,
        "source": "let document = rdocx_oxml::CT_Document::from_xml(xml).expect(\"revision document parses\");"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 22402,
        "source": "let document = rdocx_oxml::CT_Document::from_xml(xml).expect(\"revision document parses\");"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 22595,
        "source": "input.document = rdocx_oxml::CT_Document::from_xml(br#\"<w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:body><w:tbl><w:tblPr><w:tblW w:w=\"1440\" w:type=\"dxa\"/><w:tblInd w:w=\"0\" w:type=\"dxa\"/><w:tblLayout w:type=\"fixed\"/><w:tblCellMar><w:left w:w=\"108\" w:type=\"dxa\"/></w:tblCellMar></w:tblPr><w:tblGrid><w:gridCol w:w=\"1440\"/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>Left</w:t></w:r></w:p></w:tc></w:tr></w:tbl></w:body></w:document>\"#).unwrap();"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 23002,
        "source": "input.document = rdocx_oxml::CT_Document::from_xml(xml).expect(\"field document parses\");"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 23517,
        "source": "rdocx_oxml::header_footer::CT_HdrFtr::from_xml("
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 23820,
        "source": "let foreign_wrapper = rdocx_oxml::header_footer::CT_HdrFtr::from_xml("
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 23833,
        "source": "let rebound_word_prefix = rdocx_oxml::header_footer::CT_HdrFtr::from_xml("
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 24272,
        "source": "rdocx_oxml::CT_Document::from_xml(xml.as_bytes()).expect(\"stored field XML parses\");"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 24499,
        "source": "let source = rdocx_oxml::CT_Document::from_xml(xml.as_bytes()).unwrap();"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 24583,
        "source": "input.document = rdocx_oxml::CT_Document::from_xml(xml.as_bytes())"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 25566,
        "source": "let contextual = rdocx_oxml::CT_Document::from_xml("
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 25727,
        "source": "let document = rdocx_oxml::CT_Document::from_xml("
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 26268,
        "source": "let styleref = rdocx_oxml::CT_Document::from_xml("
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 26453,
        "source": "let field = rdocx_oxml::CT_Document::from_xml("
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 26483,
        "source": "let parsed = rdocx_oxml::CT_Document::from_xml("
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 26534,
        "source": "let note_document = CT_Document::from_xml(note_xml.as_bytes()).unwrap();"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 26737,
        "source": "early.document = CT_Document::from_xml(xml.as_bytes()).unwrap();"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 26979,
        "source": "let owned_body = CT_P::from_xml_fragment("
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 27633,
        "source": "let document = rdocx_oxml::CT_Document::from_xml("
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 28505,
        "source": "let aliased = CT_Document::from_xml("
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 28624,
        "source": "let mut document = rdocx_oxml::CT_Document::from_xml(xml.as_bytes()).unwrap();"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 29809,
        "source": "input.document = rdocx_oxml::CT_Document::from_xml("
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 30450,
        "source": "let document = rdocx_oxml::CT_Document::from_xml(xml).expect(\"revision XML parses\");"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 30500,
        "source": "let document = rdocx_oxml::CT_Document::from_xml(xml).unwrap();"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 30518,
        "source": "let bytes = document.to_xml().unwrap();"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 30560,
        "source": "assert_eq!(input.document.to_xml().unwrap(), bytes);"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 30579,
        "source": ".to_xml(&mut quick_xml::Writer::new(&mut image_xml))"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 30602,
        "source": "let document = rdocx_oxml::CT_Document::from_xml(xml.as_bytes()).unwrap();"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 30611,
        "source": "let bytes = document.to_xml().unwrap();"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 30785,
        "source": "assert_eq!(input.document.to_xml().unwrap(), bytes);"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 30806,
        "source": "let document = rdocx_oxml::CT_Document::from_xml(xml).expect(\"complex field parses\");"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 31517,
        "source": "input.document = CT_Document::from_xml(br#\"<w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:body><w:p><w:r><w:sym w:font=\"Wingdings\" w:char=\"F0FF\"/></w:r></w:p><w:p><w:r><w:sym w:font=\"Wingdings\" w:char=\"F0FF\"/></w:r></w:p><w:p><w:r><w:sym w:font=\"Wingdings\" w:char=\"F0A7\"/></w:r><w:r><w:sym w:font=\"Symbol\" w:char=\"F0B7\"/></w:r></w:p><w:p><w:r><w:rPr><w:rFonts w:ascii=\"Arial\"/></w:rPr><w:t>&#xF0FF;</w:t></w:r></w:p><w:p><w:r><w:rPr><w:vanish/></w:rPr><w:sym w:font=\"Symbol\" w:char=\"F0FF\"/></w:r></w:p></w:body></w:document>\"#).unwrap();"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 31518,
        "source": "let source = input.document.to_xml().unwrap();"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 31536,
        "source": "assert_eq!(input.document.to_xml().unwrap(), source);"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 31558,
        "source": "input.document = CT_Document::from_xml(br#\"<w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:body><w:p><w:pPr><w:numPr><w:ilvl w:val=\"0\"/><w:numId w:val=\"1\"/></w:numPr></w:pPr><w:r><w:t>Actual listed text</w:t></w:r></w:p></w:body></w:document>\"#).unwrap();"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 31560,
        "source": "let source = input.document.to_xml().unwrap();"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 31561,
        "source": "let numbering = input.numbering.as_ref().unwrap().to_xml().unwrap();"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 31574,
        "source": "assert_eq!(input.document.to_xml().unwrap(), source);"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 31576,
        "source": "input.numbering.as_ref().unwrap().to_xml().unwrap(),"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 31615,
        "source": "input.document = CT_Document::from_xml("
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 31664,
        "source": "input.document = CT_Document::from_xml("
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 31699,
        "source": "input.document = CT_Document::from_xml("
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 31749,
        "source": "input.document = CT_Document::from_xml("
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 31821,
        "source": "input.document = CT_Document::from_xml("
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 31855,
        "source": "input.document = CT_Document::from_xml(br#\"<w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:body><w:p><w:pPr><w:numPr><w:ilvl w:val=\"0\"/><w:numId w:val=\"1\"/></w:numPr></w:pPr><w:r><w:t>Square item</w:t></w:r></w:p><w:p><w:pPr><w:numPr><w:ilvl w:val=\"0\"/><w:numId w:val=\"2\"/></w:numPr></w:pPr><w:r><w:t>Unmapped item</w:t></w:r></w:p></w:body></w:document>\"#).unwrap();"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 31884,
        "source": "sym_input.document = CT_Document::from_xml(br#\"<w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:body><w:p><w:r><w:sym w:font=\"Wingdings 2\" w:char=\"F0A1\"/></w:r><w:r><w:sym w:font=\"Wingdings 2\" w:char=\"F0A7\"/></w:r></w:p></w:body></w:document>\"#).unwrap();"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 31926,
        "source": "input.document = CT_Document::from_xml("
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 31980,
        "source": "input.document = CT_Document::from_xml(br#\"<w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:body><w:p><w:pPr><w:pStyle w:val=\"BaseInd\"/></w:pPr><w:r><w:t>Case0</w:t></w:r></w:p><w:p><w:pPr><w:pStyle w:val=\"Derived\"/></w:pPr><w:r><w:t>Case1</w:t></w:r></w:p><w:p><w:pPr><w:pStyle w:val=\"BaseInd\"/><w:ind w:left=\"0\" w:firstLine=\"0\"/></w:pPr><w:r><w:t>Case2</w:t></w:r></w:p><w:p><w:pPr><w:pStyle w:val=\"DerivedH\"/></w:pPr><w:r><w:t>Case3</w:t></w:r></w:p><w:p><w:pPr><w:pStyle w:val=\"HangOver\"/></w:pPr><w:r><w:t>Case4</w:t></w:r></w:p><w:p><w:pPr><w:ind w:left=\"720\" w:firstLine=\"360\" w:hanging=\"720\"/></w:pPr><w:r><w:t>CaseBoth</w:t></w:r></w:p></w:body></w:document>\"#).unwrap();"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 32009,
        "source": "input.document = CT_Document::from_xml(format!("
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 32109,
        "source": "input.document = CT_Document::from_xml("
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 32185,
        "source": "input.document = CT_Document::from_xml(format!(r#\"<w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:wp=\"http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing\" xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" xmlns:wps=\"http://schemas.microsoft.com/office/word/2010/wordprocessingShape\"><w:body><w:p><w:pPr><w:pStyle w:val=\"Policy\"/>{policy}</w:pPr>{run}{anchor}</w:p><w:sectPr><w:textDirection w:val=\"tbRl\"/></w:sectPr></w:body></w:document>\"#).as_bytes()).unwrap();"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 32223,
        "source": "input.document = CT_Document::from_xml(br#\"<w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:body><w:p><w:pPr><w:numPr><w:ilvl w:val=\"0\"/><w:numId w:val=\"1\"/></w:numPr></w:pPr><w:r><w:rPr><w:rFonts w:ascii=\"Body Requested\" w:hAnsi=\"Body Requested\"/></w:rPr><w:t>item</w:t></w:r><w:r><w:sym w:font=\"Symbol Requested\" w:char=\"0041\"/></w:r><w:fldSimple w:instr=\"FOO\"><w:r><w:rPr><w:rFonts w:ascii=\"Field Requested\" w:hAnsi=\"Field Requested\"/></w:rPr><w:t>field</w:t></w:r></w:fldSimple><w:ruby><w:rubyPr/><w:rt><w:r><w:rPr><w:rFonts w:ascii=\"Ruby Requested\" w:hAnsi=\"Ruby Requested\"/></w:rPr><w:t>ruby</w:t></w:r></w:rt><w:rubyBase><w:r><w:rPr><w:rFonts w:ascii=\"Base Requested\" w:hAnsi=\"Base Requested\"/></w:rPr><w:t>base</w:t></w:r></w:rubyBase></w:ruby></w:p></w:body></w:document>\"#).unwrap();"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 32369,
        "source": "input.document = CT_Document::from_xml(isolated.as_bytes()).expect(\"section XML\");"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 32393,
        "source": "input.document = CT_Document::from_xml(xml.as_bytes()).expect(\"mixed section XML\");"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 32482,
        "source": "let mut plain = CT_P::from_xml_fragment(format!(r#\"<w:p xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\">{ppr}</w:p>\"#).as_bytes()).unwrap();"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 33219,
        "source": "let mut note=CT_P::from_xml_fragment(format!(r#\"<w:p xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:pPr><w:tabs><w:tab w:val=\"left\" w:pos=\"240\"/></w:tabs><w:ind w:left=\"240\" w:hanging=\"240\"/></w:pPr><w:r><w:{marker}/></w:r><w:r><w:tab/></w:r></w:p>\"#).as_bytes()).unwrap();"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 33429,
        "source": "let mut note = CT_P::from_xml_fragment(br#\"<w:p xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:r><w:footnoteRef/></w:r></w:p>\"#).unwrap();"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 33569,
        "source": "paragraphs: vec![CT_P::from_xml_fragment(br#\"<w:p xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:r><w:continuationSeparator/></w:r></w:p>\"#).unwrap()],"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 33577,
        "source": "let mut p = if index==0 {CT_P::from_xml_fragment(br#\"<w:p xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:r><w:footnoteRef/></w:r></w:p>\"#).unwrap()}else{CT_P::new()};"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 33805,
        "source": "CT_P::from_xml_fragment(format!(r#\"<w:p xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:pPr><w:spacing w:before=\"0\" w:after=\"0\" w:line=\"{}\" w:lineRule=\"exact\"/></w:pPr><w:r><w:t>{label}</w:t></w:r></w:p>\"#, height * 20).as_bytes()).unwrap()"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 34080,
        "source": "let bytes = input.document.to_xml().unwrap();"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 34081,
        "source": "input.document = rdocx_oxml::document::CT_Document::from_xml(&bytes).unwrap();"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 34082,
        "source": "assert_eq!(input.document.to_xml().unwrap(), bytes);"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 35493,
        "source": "input.document = CT_Document::from_xml(xml.as_bytes()).unwrap();"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 35494,
        "source": "let before = input.document.to_xml().unwrap();"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 35498,
        "source": "assert_eq!(input.document.to_xml().unwrap(), before);"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 35503,
        "source": "let field_document = rdocx_oxml::CT_Document::from_xml("
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 35544,
        "source": "let before = input.document.to_xml().unwrap();"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 35557,
        "source": "assert_eq!(input.document.to_xml().unwrap(), before);"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 35568,
        "source": "let field_document = rdocx_oxml::CT_Document::from_xml("
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 35775,
        "source": "input.document = rdocx_oxml::CT_Document::from_xml(xml).expect(\"field document parses\");"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 35785,
        "source": "input.document = rdocx_oxml::CT_Document::from_xml(xml).expect(\"field document parses\");"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 35811,
        "source": "input.document = rdocx_oxml::CT_Document::from_xml(xml).expect(\"field document parses\");"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 36263,
        "source": "let source = input.document.to_xml().unwrap();"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 36290,
        "source": "assert_eq!(input.document.to_xml().unwrap(), source);"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 36984,
        "source": "input.document = CT_Document::from_xml(xml).expect(\"document parses\");"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 37073,
        "source": "let part = CT_HdrFtr::from_xml("
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 37077,
        "source": "let body = CT_Document::from_xml("
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 37117,
        "source": "let mut doc=CT_Document::from_xml(format!(r#\"<w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:body>{story}</w:body></w:document>\"#).as_bytes()).unwrap();"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 37126,
        "source": "paragraph.to_xml(&mut writer).unwrap();"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 37145,
        "source": "pending.extend(CT_P::from_xml_fragment(raw.as_bytes()).unwrap().runs);"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 37149,
        "source": "paragraph.to_xml(&mut writer).unwrap();"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 37817,
        "source": "part.to_xml_footer().unwrap()"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 37819,
        "source": "part.to_xml_header().unwrap()"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 37821,
        "source": "let parsed = rdocx_oxml::header_footer::CT_HdrFtr::from_xml(&bytes).unwrap();"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 37831,
        "source": "CT_Document::from_xml(&document.to_xml().unwrap())"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 38107,
        "source": "CT_P::from_xml_fragment(format!(r#\"<w:p xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\">{xml}</w:p>\"#).as_bytes()).unwrap()"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 38109,
        "source": "let body = CT_Document::from_xml(format!(r#\"<w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:body>{}<w:p><w:pPr><w:spacing w:before=\"0\" w:after=\"0\" w:line=\"240\" w:lineRule=\"exact\"/></w:pPr><w:r><w:t>NOTE_REFERENCE</w:t></w:r><w:r><w:footnoteReference w:id=\"1\"/></w:r></w:p></w:body></w:document>\"#,p(\"BODY_MARK\")).as_bytes()).unwrap();"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 38115,
        "source": "let doc=CT_Document::from_xml(format!(r#\"<w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:body>{}</w:body></w:document>\"#,p(&format!(\"NOTE_{i:03}\"))).as_bytes()).unwrap();"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 38584,
        "source": "let source = threshold_input.document.to_xml().unwrap();"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 38605,
        "source": "assert_eq!(threshold_input.document.to_xml().unwrap(), source);"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 38620,
        "source": "let heading = CT_P::from_xml_fragment(br#\"<w:p xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:pPr><w:pStyle w:val=\"Heading1\"/></w:pPr><w:r><w:t>AVATAR To</w:t></w:r></w:p>\"#).unwrap();"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 38667,
        "source": "let source = input.document.to_xml().unwrap();"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 38707,
        "source": "assert_eq!(input.document.to_xml().unwrap(), source);"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 38721,
        "source": "repeated_input.document = rdocx_oxml::CT_Document::from_xml(xml.as_bytes()).unwrap();"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 39326,
        "source": "CT_P::from_xml_fragment(br#\"<w:p xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:pPr><w:spacing w:before=\"0\" w:after=\"0\" w:line=\"240\" w:lineRule=\"exact\"/></w:pPr><w:r><w:t>BODY_MARK</w:t></w:r></w:p>\"#).unwrap(),"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 39410,
        "source": "CT_P::from_xml_fragment(xml.as_bytes()).unwrap(),"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 39483,
        "source": "Box::new(CT_P::from_xml_fragment(xml.as_bytes()).unwrap()),"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 39511,
        "source": "let paragraph = CT_P::from_xml_fragment(br#\"<w:p xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:pPr><w:spacing w:before=\"0\" w:after=\"0\" w:line=\"240\" w:lineRule=\"exact\"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii=\"Arial\" w:hAnsi=\"Arial\"/></w:rPr><w:t>BODY_MARK</w:t></w:r></w:p>\"#).unwrap();"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 39715,
        "source": "input.document.body.content = CT_Document::from_xml("
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 39782,
        "source": "input.document = CT_Document::from_xml(format!(r#\"<w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:body>{body}</w:body></w:document>\"#).as_bytes()).unwrap();"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 39823,
        "source": "input.document = CT_Document::from_xml(xml).unwrap();"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 39901,
        "source": "input.document = rdocx_oxml::document::CT_Document::from_xml(format!("
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 39905,
        "source": "let xml = String::from_utf8(input.document.to_xml().unwrap())"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 39908,
        "source": "input.document = CT_Document::from_xml(xml.as_bytes()).unwrap();"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 40114,
        "source": "let document = rdocx_oxml::document::CT_Document::from_xml(br#\"<w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:body><w:sectPr><w:pgNumType w:fmt=\"lowerRoman\"/><w:pgNumType w:fmt=\"decimal\"/><w:sectPrChange w:id=\"3\" w:author=\"A\"><w:sectPr><w:pgNumType w:fmt=\"upperLetter\"/></w:sectPr></w:sectPrChange></w:sectPr></w:body></w:document>\"#).unwrap();"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 40239,
        "source": "let bytes = input.document.to_xml().unwrap();"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 40252,
        "source": "assert_eq!(input.document.to_xml().unwrap(), bytes);"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 40366,
        "source": "let bytes = input.document.to_xml().unwrap();"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 40368,
        "source": "reopened.document = CT_Document::from_xml(&bytes).unwrap();"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 40402,
        "source": "CT_Document::from_xml(xml.replace(\"upperRoman\", fmt).as_bytes()).unwrap();"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 40531,
        "source": "let xml = String::from_utf8(input.document.to_xml().unwrap())"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 40534,
        "source": "input.document = CT_Document::from_xml(xml.as_bytes()).unwrap();"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 40557,
        "source": "input.document = CT_Document::from_xml("
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 40558,
        "source": "String::from_utf8(input.document.to_xml().unwrap())"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 40791,
        "source": "input.document = CT_Document::from_xml(xml.as_bytes()).unwrap();"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 40918,
        "source": "input.document = CT_Document::from_xml(xml.as_bytes()).unwrap();"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 41044,
        "source": "input.document = rdocx_oxml::CT_Document::from_xml(xml.as_bytes()).unwrap();"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 41134,
        "source": "let bytes = input.document.to_xml().unwrap();"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 41231,
        "source": "assert_eq!(input.document.to_xml().unwrap(), bytes);"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 41264,
        "source": "input.document = rdocx_oxml::CT_Document::from_xml(xml.as_bytes()).unwrap();"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 41293,
        "source": "let bytes = input.document.to_xml().unwrap();"
      },
      {
        "path": "crates/rdocx-layout/src/engine.rs",
        "line": 41395,
        "source": "assert_eq!(input.document.to_xml().unwrap(), bytes);"
      },
      {
        "path": "crates/rdocx-html/src/lib.rs",
        "line": 472,
        "source": "input.document = CT_Document::from_xml(xml.as_bytes()).unwrap();"
      },
      {
        "path": "crates/rdocx-html/src/lib.rs",
        "line": 556,
        "source": "let document = CT_Document::from_xml(xml.as_bytes()).unwrap();"
      },
      {
        "path": "crates/rdocx-html/src/lib.rs",
        "line": 614,
        "source": "let document = CT_Document::from_xml(xml.as_bytes()).unwrap();"
      },
      {
        "path": "crates/rdocx-html/src/lib.rs",
        "line": 690,
        "source": "let parsed = CT_Document::from_xml(field_xml.as_bytes()).unwrap();"
      },
      {
        "path": "crates/rdocx-html/src/lib.rs",
        "line": 713,
        "source": "input.document = CT_Document::from_xml(xml.as_bytes()).unwrap();"
      },
      {
        "path": "crates/rdocx-html/src/lib.rs",
        "line": 844,
        "source": "input.document = CT_Document::from_xml(xml.as_bytes()).unwrap();"
      },
      {
        "path": "crates/rdocx-html/src/lib.rs",
        "line": 1018,
        "source": "let original = CT_Document::from_xml(xml.as_bytes()).unwrap();"
      },
      {
        "path": "crates/rdocx-html/src/lib.rs",
        "line": 1213,
        "source": "let snapshot_serialization = model.to_xml();"
      },
      {
        "path": "crates/rdocx-html/src/lib.rs",
        "line": 1218,
        "source": "let live_serialization = input.document.to_xml();"
      },
      {
        "path": "crates/rdocx-html/src/lib.rs",
        "line": 1223,
        "source": "let original_serialization = original.to_xml();"
      },
      {
        "path": "crates/rdocx-html/src/lib.rs",
        "line": 1238,
        "source": "let reopened = CT_Document::from_xml(&before_xml).unwrap();"
      },
      {
        "path": "crates/rdocx-html/src/lib.rs",
        "line": 1429,
        "source": "let source = input.document.to_xml().unwrap();"
      },
      {
        "path": "crates/rdocx-html/src/lib.rs",
        "line": 1441,
        "source": "assert_eq!(input.document.to_xml().unwrap(), source, \"{name}\");"
      },
      {
        "path": "crates/rdocx-html/src/lib.rs",
        "line": 1520,
        "source": "let document = CT_Document::from_xml(xml.as_bytes()).unwrap();"
      },
      {
        "path": "crates/rdocx-html/src/lib.rs",
        "line": 1688,
        "source": "let document = CT_Document::from_xml(br#\"<w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:body><w:p><w:fldSimple w:instr=\" IF \"><w:ins w:id=\"4\" w:author=\"Ada\"><w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r><w:r><w:noBreakHyphen/></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r></w:ins></w:fldSimple></w:p></w:body></w:document>\"#).unwrap();"
      },
      {
        "path": "crates/rdocx-html/src/lib.rs",
        "line": 1768,
        "source": "input.document = CT_Document::from_xml(xml.as_bytes()).unwrap();"
      },
      {
        "path": "crates/rdocx-html/src/lib.rs",
        "line": 1769,
        "source": "let before = input.document.to_xml().unwrap();"
      },
      {
        "path": "crates/rdocx-html/src/lib.rs",
        "line": 1787,
        "source": "assert_eq!(input.document.to_xml().unwrap(), before);"
      },
      {
        "path": "crates/rdocx-html/src/lib.rs",
        "line": 1795,
        "source": "let document = CT_Document::from_xml("
      },
      {
        "path": "crates/rdocx-html/src/lib.rs",
        "line": 1868,
        "source": "let document = CT_Document::from_xml("
      },
      {
        "path": "crates/rdocx-html/src/lib.rs",
        "line": 2038,
        "source": "document: CT_Document::from_xml(xml.as_bytes()).unwrap(),"
      },
      {
        "path": "crates/rdocx-html/src/lib.rs",
        "line": 2044,
        "source": "let before = input.document.to_xml().unwrap();"
      },
      {
        "path": "crates/rdocx-html/src/lib.rs",
        "line": 2061,
        "source": "assert_eq!(input.document.to_xml().unwrap(), before);"
      },
      {
        "path": "crates/rdocx-html/src/lib.rs",
        "line": 2114,
        "source": "input.document = CT_Document::from_xml(xml.as_bytes()).unwrap();"
      },
      {
        "path": "crates/rdocx-html/src/lib.rs",
        "line": 2223,
        "source": "let bytes = input.document.to_xml().unwrap();"
      },
      {
        "path": "crates/rdocx-html/src/lib.rs",
        "line": 2389,
        "source": "assert_eq!(input.document.to_xml().unwrap(), bytes);"
      }
    ]
  }
}
```

### Independent design assessment and dependency snapshot

Full contract pass4 is a fresh independent full assessment with1D0S0N, prior D3/D4/D5 closed and only D6 open. Affected pass5 is0D0S0N, independently closes D6/Q1354 and preserves the clean full4 material. No new unchanged confirmation pass is required or claimed. These are design assessments, not an implementation microscope or actual API success. Their exact durable canonical report hashes are:

```json
{
  ".claude/reviews/F-X405-contract-pass-1.md": {
    "bytes": 9379,
    "sha256": "d65a2bca186596af062965f8a779dce5a66a6182d575f13c48d8e3c231643d17"
  },
  ".claude/reviews/F-X405-contract-pass-2.md": {
    "bytes": 7832,
    "sha256": "01e5d52232d2096f3b73c33733872cbc4b467c7931c65618f6ffe4619b4723cd"
  },
  ".claude/reviews/F-X405-contract-pass-3.md": {
    "bytes": 14708,
    "sha256": "95c77a2ff8afdcc1530c2978d29996a1aa3fcadbc9c3e3ef9898902144e941da"
  },
  ".claude/reviews/F-X405-contract-pass-4.md": {
    "bytes": 10394,
    "sha256": "033764e85277ef3b59e451939757f0a90f1624ca5108f0e17ec6b9791848ac91"
  },
  ".claude/reviews/F-X405-contract-pass-5.md": {
    "bytes": 7682,
    "sha256": "4ccd815aebcdb82468fd58f83bea8c9222071bf20aa5d95613dc92ce999e54f1"
  }
}
```

Actual existing dependency records and read-only ancestor checks follow. Every integration/LOCAL is an ancestor of the recorded Root HEAD. F329 retains its preexisting completed owner string, which this proposal does not clean up. Root must rerun its actual changed-metadata policy at adoption. No F405 source Base or implementation claim exists:

```json
{
  "authority": "read-only existing status/ancestry, no new work or completion",
  "Root_HEAD": "c6480e2657c1166a3601a82ff5e4231ae691c2d2",
  "features": {
    "F-X329": {
      "Root_state": {
        "base": "87e1958ceb446de6f6a15864405f176817077d03",
        "branch": "work/f-x329-claude",
        "handoff": "consumed",
        "head": "049434cbf8c5e0c93c1db85924eec8093e5ee4a5",
        "integration_commit": "615790ca",
        "notes": [
          "2026-11-13 registered under Q-S961-INT-39"
        ],
        "owner": "claude",
        "size": "M",
        "state": "completed",
        "title": "Give template range copies their own header pictures and references",
        "worktree": "/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x329-claude"
      },
      "BACKLOG_done": true,
      "CURRENT_done": true,
      "plan_status": "approved",
      "ancestry": {
        "integration": {
          "commit": "615790caa7686479ee9f1e3c3be48e424b553eec",
          "ancestor_exit": 0
        },
        "LOCAL": {
          "commit": "9eeeec646bc350e1f0ca80a1b05f11d2efcd6f80",
          "ancestor_exit": 0
        }
      }
    },
    "F-X331": {
      "Root_state": {
        "base": "aee9805920781706ad4b2cf860160edac21dfdab",
        "branch": "work/f-x331-codex",
        "handoff": "consumed",
        "head": "eb8061e1aa289fb0d5f3e1cd7179f37e71714233",
        "integration_commit": "71b2cb7d",
        "notes": [
          "2026-11-13 registered under Q-S961-INT-41"
        ],
        "owner": null,
        "size": "S",
        "state": "completed",
        "title": "Keep references from outside a template range resolving to its repeated bookmarks",
        "wave": 18,
        "worktree": "/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x331-codex"
      },
      "BACKLOG_done": true,
      "CURRENT_done": true,
      "plan_status": "approved",
      "ancestry": {
        "integration": {
          "commit": "71b2cb7d",
          "ancestor_exit": 0
        },
        "LOCAL": {
          "commit": "891151dac2a92dbace0c6641192fa4652d2ef3f8",
          "ancestor_exit": 0
        }
      }
    },
    "F-X372": {
      "Root_state": {
        "base": "c0f1db58c31ad478c2d190c508b717ea077cb584",
        "branch": "work/f-x372-codex",
        "handoff": "consumed",
        "head": "b1515833ca966adb31a57d2539a62a99732459c8",
        "integration_commit": "9b95019952002e5186a81976b1edab067ab1a0aa",
        "owner": null,
        "size": "S",
        "state": "completed",
        "title": "Align template callback aggregate expectations with original owners",
        "worktree": "/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x372-codex"
      },
      "BACKLOG_done": true,
      "CURRENT_done": true,
      "plan_status": "approved",
      "ancestry": {
        "integration": {
          "commit": "9b95019952002e5186a81976b1edab067ab1a0aa",
          "ancestor_exit": 0
        },
        "LOCAL": {
          "commit": "ebaa730eedd0889d8b811a869187d3f61e70659c",
          "ancestor_exit": 0
        }
      }
    }
  },
  "F-X405_current": {
    "owner": null,
    "size": "M",
    "state": "draft",
    "title": "Preserve current Body ownership through empty nested template results"
  }
}
```

### Preapproval primary-source and authority snapshot

These read identities distinguish the actual reviewed source/API facts from proposed callables. Root must recheck actual post-F378 boundary applicability before applying metadata or starting F405.

```json
{
  "authority": "preapproval read-only snapshot, not self-authorizing state",
  "Root_HEAD": "c6480e2657c1166a3601a82ff5e4231ae691c2d2",
  "files": {
    "crates/rdocx-oxml/src/document.rs": {
      "bytes": 1543162,
      "sha256": "05b310c80bf75078136dcf463375ef958cba03d878821a8ab7e44a5470e4440c"
    },
    "crates/rdocx-oxml/src/text.rs": {
      "bytes": 2304347,
      "sha256": "558c79bbf65cfecd54078bdc00c4ded850126a9eece325d6ce47264c28c3fb51"
    },
    "crates/rdocx-oxml/src/drawing.rs": {
      "bytes": 165318,
      "sha256": "acc5a69b643925ac82e72a179b013fcd9a34e5298860cf7330b321445050c53d"
    },
    "crates/rdocx-oxml/src/revision.rs": {
      "bytes": 203887,
      "sha256": "17d0f08ca3f78a9acd36ea323c24b589f4e61df9353f655e0ed3008f6b87b543"
    },
    "crates/rdocx-oxml/src/content_control.rs": {
      "bytes": 216878,
      "sha256": "0b03fa178123a06f1a7c65acaec802056336c27f873617edf48506655f011b85"
    },
    "crates/rdocx-oxml/src/table.rs": {
      "bytes": 295619,
      "sha256": "30d040dd74bec49bdc97c790e1cf4a38c35aa6bf3909236c4b7d1a5c505d6ef7"
    },
    "crates/rdocx-oxml/src/comments.rs": {
      "bytes": 59802,
      "sha256": "941249062a1ea55bda1b8be358122ceb94cecfc78b17ee6317533254c9ad60d4"
    },
    "crates/rdocx-oxml/src/footnotes.rs": {
      "bytes": 28105,
      "sha256": "097ff0800ba28f91a06f8edfae20e803a6b2bf0f091c553605982d20c26b1100"
    },
    "crates/rdocx-oxml/src/header_footer.rs": {
      "bytes": 81453,
      "sha256": "69bfb0cc32ee3a659dfe5f1b88b2c709294290a5abcdbe3e5c93599ecb3b72c0"
    },
    "crates/rdocx-oxml/src/placeholder.rs": {
      "bytes": 309433,
      "sha256": "4156eb334a405163e44b96564627599bc2948a913396c7abb4465808197e51d1"
    },
    "crates/rdocx-oxml/src/glossary.rs": {
      "bytes": 118264,
      "sha256": "75e1627df37b7e8a5d7adc490b67be154d4ebec9b57c5c1363713761683dee88"
    },
    "crates/rdocx-oxml/src/properties.rs": {
      "bytes": 78985,
      "sha256": "6a6830c098f8e8ceb4521dfaba605c98610abe4f616ba357789f2debb4f47dc1"
    },
    "crates/rdocx-oxml/src/paragraph_properties.rs": {
      "bytes": 267539,
      "sha256": "f5684a8509c93b7ef1d41b86778cc2776dc719fd13e309d5cce1cb2f1805b738"
    },
    "crates/rdocx-oxml/src/run_properties.rs": {
      "bytes": 216233,
      "sha256": "3784fa75d8bf66aee32ff74e0312c10e3fe5dc0d50a2e78aec60983c175a2637"
    },
    "crates/rdocx/src/document.rs": {
      "bytes": 5131789,
      "sha256": "24f25134078ff237da47a9a60c7c2a0a6cd836213bf5963074a0710f50daf28c"
    },
    "crates/rdocx/src/template.rs": {
      "bytes": 294654,
      "sha256": "8b5f105d4a4a8ed815089d9ecaed8b305705411d719f3cbc8b5ab9c1e10956fa"
    },
    "crates/rdocx/src/field.rs": {
      "bytes": 1946792,
      "sha256": "6ab4926016047f3851c32f2593be839d72ac46017e20f3237112a63073d05405"
    },
    "crates/rdocx/src/comparison.rs": {
      "bytes": 2696003,
      "sha256": "31c31b7401800e40278c8be80a4a65840cde048f600703f47a2676f0df46ecc4"
    },
    "crates/rdocx-layout/src/table.rs": {
      "bytes": 114200,
      "sha256": "5895a7acbc929ac4f2b84318a224928604875e0f791d260bfcf3b447f4f035a4"
    },
    "crates/rdocx/tests/integration_test.rs": {
      "bytes": 2443749,
      "sha256": "329c7af117dd34e998a830c20eae1b8f6de19f3acb134807cd960fcb70f3a826"
    },
    "crates/rdocx/tests/regression_test.rs": {
      "bytes": 45413343,
      "sha256": "58e3b0e7588c275da7e1bd623fdd6a9a8ae48ab50bfa455ab53393380d073bd0"
    },
    "rust-toolchain.toml": {
      "bytes": 103,
      "sha256": "c51c8084b6d455abcfbd2723cb3aaa55a2abfd8cba4a0deae629582d295c46c9"
    },
    "crates/rdocx-oxml/src/math.rs": {
      "bytes": 174638,
      "sha256": "3c9cac7941b05ee13468a24a7c73a15c332fa867969e3ec3d7b226c129966fe5"
    },
    "crates/rdocx-oxml/src/borders.rs": {
      "bytes": 62765,
      "sha256": "465106f21495849fece5fe3f289a4ff0bacd616ba93ff730070cbc0786dc0b88"
    },
    "crates/rdocx-oxml/src/ruby.rs": {
      "bytes": 36043,
      "sha256": "5b8e46db8906c8a40b99fbb4c4a759a56867ae43ffb5ba534ef820d4ad6a2e21"
    },
    ".claude/plans/F-X405-design.md": {
      "bytes": 86863,
      "sha256": "db57a9337c9116737780d519bf07bee81c9c94dbc9ac60fd4c32aecdb782dc7a"
    },
    ".claude/plans/F-X352-design.md": {
      "bytes": 292159,
      "sha256": "b64cf12b9714602fbbdd44e2288420b4872a3443b3573446d07d0d5edd24eb52"
    },
    ".claude/reviews/F-X405-contract-pass-1.md": {
      "bytes": 9379,
      "sha256": "d65a2bca186596af062965f8a779dce5a66a6182d575f13c48d8e3c231643d17"
    },
    ".claude/scratch/F-X352-q504-model-byte-slots-20261122/CONTRACT.md": {
      "bytes": 19897,
      "sha256": "1f561455429ed821cb34abcdfb654f3a45d2268e0647754abab617c9515df71b"
    },
    ".claude/scratch/F-X352-q504-model-leaf-math-slots-20261122/CONTRACT.md": {
      "bytes": 22522,
      "sha256": "7461857392d6f006317f8f267a841318c35d3bafab9358130b240a8d0c39ca0f"
    },
    ".claude/scratch/F-X352-q537-q538-model-root-routing-revision2-20261122/LEDGER.md": {
      "bytes": 23827,
      "sha256": "a409804b49d0b6f1fd243f7475ecd1cc6a7baf1c89eb6c1cd2eafe065c393ea6"
    },
    "crates/rdocx/src/run.rs": {
      "bytes": 76165,
      "sha256": "73d631cabd37b8a05b35aaafc7afe34da93f9cf0c0e47a2ad9c6d0843a319fd9"
    },
    "crates/rdocx-html/src/emitter.rs": {
      "bytes": 29184,
      "sha256": "192a41f85e63e3b6d40a906706db9209983dfc3710cfe5a5a03eadd04e89cc84"
    },
    "crates/rdocx-layout/src/engine.rs": {
      "bytes": 1731410,
      "sha256": "ddb00d85f5e3f9bba4545599ea896e60824bdebcb1211b699e363dc5f6cc8210"
    },
    "crates/oxml-opc/src/package.rs": {
      "bytes": 270834,
      "sha256": "ef62a59206f09973ff89dfce86666042122eaafe360811ee99153a62cee6df47"
    },
    ".claude/reviews/F-X405-contract-pass-2.md": {
      "bytes": 7832,
      "sha256": "01e5d52232d2096f3b73c33733872cbc4b467c7931c65618f6ffe4619b4723cd"
    },
    "CLAUDE.md": {
      "bytes": 8699,
      "sha256": "c2d984bafcc891cb0cd0170209152173202c783c622e9349141f056f4380f5ca"
    },
    ".claude/WORKFLOW.md": {
      "bytes": 29009,
      "sha256": "7f2f842efb930e4e8330bd2260ab8e1427c7a434a64dde887a6b16e2f5db98b8"
    },
    ".claude/commands/design.md": {
      "bytes": 16978,
      "sha256": "4200a5757cddf34660e649d3cf88c6e16f509324eed75745dfca30208becccd4"
    },
    "crates/rdocx-layout/src/lib.rs": {
      "bytes": 30144,
      "sha256": "fba9321e03583cbfd023a91fcf5573e0bd10638c72ad6c70bca5e51f43b8c47d"
    },
    "crates/rdocx-layout/src/input.rs": {
      "bytes": 17895,
      "sha256": "739317e6a6ff66a60d14d0f12314a80ebe46ff4fc1228add6835d82e5ebb346c"
    },
    "crates/rdocx-layout/Cargo.toml": {
      "bytes": 787,
      "sha256": "ef71e13977d0a07693acae3b764abfc7927fdb504a75a46b5e7ae68b4a68137a"
    },
    "crates/rdocx-html/src/lib.rs": {
      "bytes": 112180,
      "sha256": "6510432b7ae46ca59e94b605df6f95d7d7498febd04d79b4d208b077e94375ab"
    },
    "crates/rdocx-html/src/markdown.rs": {
      "bytes": 77537,
      "sha256": "2bf6331679feb229257edb612603acc2620ba8180137522c638593b3fc59042c"
    },
    "crates/rdocx-html/Cargo.toml": {
      "bytes": 483,
      "sha256": "889f24505358f1d9ac124a836ac17b86776c8b1837b64d9cab93f0f09d87761c"
    },
    ".claude/plans/F-X339-design.md": {
      "bytes": 64785,
      "sha256": "167c5d960b3f854f18c6af2e324fc8f035245e550b3f136e23735cd29e1715de"
    },
    ".claude/plans/F-X362-design.md": {
      "bytes": 315331,
      "sha256": "d3d18ac5f2ec62a040f368bbe6564fc2bd647c7a279cb8fa7e471ff79b017fbe"
    },
    ".claude/reviews/F-X405-contract-pass-3.md": {
      "bytes": 14708,
      "sha256": "95c77a2ff8afdcc1530c2978d29996a1aa3fcadbc9c3e3ef9898902144e941da"
    },
    "docs/hld/03-architecture.md": {
      "bytes": 325995,
      "sha256": "6c69d9e42c08e482afd327d9ca8b96570fcfbd52c3a7c205f1026f775b94ce21"
    },
    "docs/hld/04-opc-and-packaging.md": {
      "bytes": 269614,
      "sha256": "59502afcb88205b40d9d31a28a2f177ee6d71de5a1e1018be6cfd2bdd8a3d588"
    },
    "docs/hld/10-bindings-spec.md": {
      "bytes": 438116,
      "sha256": "e28c254d5cb29e7afc1f668978c0f9b051e11b738969bd002c04571c02e7ca5b"
    },
    "docs/hld/12-testing-strategy.md": {
      "bytes": 478629,
      "sha256": "360da70a3f3f609ac78965749ae911a07fc7557fc8ced2716558cbc7ef16f9a1"
    },
    "docs/hld/14-development-backlog.md": {
      "bytes": 2057165,
      "sha256": "c885004397373e7cfd6127aaf6628336fe2cbcd1e9f8db72059bb0c10a2caf98"
    },
    ".claude/scratch/F-X378-owned-HLD-currentRoot-adoption-20261129/ADOPTION.json": {
      "bytes": 1972,
      "sha256": "79f2aaf1025e81ab95514ffdba4e8cb133cf2a33c88dacee8a018dfdcbadc0eb"
    },
    ".claude/reviews/F-X405-contract-pass-4.md": {
      "bytes": 10394,
      "sha256": "033764e85277ef3b59e451939757f0a90f1624ca5108f0e17ec6b9791848ac91"
    },
    "docs/sprints/CURRENT_SPRINT.md": {
      "bytes": 1676964,
      "sha256": "2e62653edb05726e5d31908ebe797f3d4078438411b44ef8cca9287fb541b814"
    },
    "docs/sprints/BACKLOG.md": {
      "bytes": 1430362,
      "sha256": "bba212b4887550a52e5392b19a37423cdaa1e646ff089e21703cbc9bf00d9a5d"
    },
    "crates/oxml-layout/src/font.rs": {
      "bytes": 379184,
      "sha256": "890a7537a21c888e0943fa27eeddae800970af76eacd466cc9283d3e00a11470"
    },
    ".claude/skills/risk-routing.md": {
      "bytes": 8123,
      "sha256": "37e07da7e72a9c4f32195f290ffb12a2db7b11450e8229b4261fbe129b730f2e"
    },
    ".claude/scratch/S96.1-run.json": {
      "bytes": 2867598,
      "sha256": "e92e0b9a9a8b3d01247c5f087797246197e523cf26e21d5e95bc3933a6efd36d"
    },
    ".claude/plans/F-X329-design.md": {
      "bytes": 48243,
      "sha256": "2ffa7d601fe278c671956ae6f554951da05711ae3bd9e1fdc8daae4ce6e033f5"
    },
    ".claude/plans/F-X331-design.md": {
      "bytes": 60721,
      "sha256": "bc25030943d6b59a02b016d90f6ce2e4c058e9ab54e8381f8800fa455fb054b4"
    },
    ".claude/plans/F-X372-design.md": {
      "bytes": 28953,
      "sha256": "f54c68dacab639044a2969214d3a8e93dcb665855c4ea5ea9258330971f44468"
    }
  },
  "review_records": {
    ".claude/reviews/F-X405-contract-pass-1.md": {
      "bytes": 9379,
      "sha256": "d65a2bca186596af062965f8a779dce5a66a6182d575f13c48d8e3c231643d17"
    },
    ".claude/reviews/F-X405-contract-pass-2.md": {
      "bytes": 7832,
      "sha256": "01e5d52232d2096f3b73c33733872cbc4b467c7931c65618f6ffe4619b4723cd"
    },
    ".claude/reviews/F-X405-contract-pass-3.md": {
      "bytes": 14708,
      "sha256": "95c77a2ff8afdcc1530c2978d29996a1aa3fcadbc9c3e3ef9898902144e941da"
    },
    ".claude/reviews/F-X405-contract-pass-4.md": {
      "bytes": 10394,
      "sha256": "033764e85277ef3b59e451939757f0a90f1624ca5108f0e17ec6b9791848ac91"
    },
    ".claude/reviews/F-X405-contract-pass-5.md": {
      "bytes": 7682,
      "sha256": "4ccd815aebcdb82468fd58f83bea8c9222071bf20aa5d95613dc92ce999e54f1"
    }
  },
  "reviewed_image6": {
    "bytes": 272593,
    "sha256": "04cddbeb877c227e26d685b6ca490fdcfc76a56233538d860f396a19b466cfb8"
  },
  "reviewed_manifest6": {
    "bytes": 3398,
    "sha256": "3289e8543f9e2d8f8a0b6c57c5fd628b7a44f23ac4f6ff6ef2cd19428a496b97"
  },
  "changed_from_reviewed_source_bindings8": [
    "crates/rdocx/src/document.rs",
    "crates/rdocx/src/template.rs",
    "crates/rdocx/src/field.rs"
  ],
  "dependencies_observed": {
    "authority": "read-only existing status/ancestry, no new work or completion",
    "Root_HEAD": "c6480e2657c1166a3601a82ff5e4231ae691c2d2",
    "features": {
      "F-X329": {
        "Root_state": {
          "base": "87e1958ceb446de6f6a15864405f176817077d03",
          "branch": "work/f-x329-claude",
          "handoff": "consumed",
          "head": "049434cbf8c5e0c93c1db85924eec8093e5ee4a5",
          "integration_commit": "615790ca",
          "notes": [
            "2026-11-13 registered under Q-S961-INT-39"
          ],
          "owner": "claude",
          "size": "M",
          "state": "completed",
          "title": "Give template range copies their own header pictures and references",
          "worktree": "/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x329-claude"
        },
        "BACKLOG_done": true,
        "CURRENT_done": true,
        "plan_status": "approved",
        "ancestry": {
          "integration": {
            "commit": "615790caa7686479ee9f1e3c3be48e424b553eec",
            "ancestor_exit": 0
          },
          "LOCAL": {
            "commit": "9eeeec646bc350e1f0ca80a1b05f11d2efcd6f80",
            "ancestor_exit": 0
          }
        }
      },
      "F-X331": {
        "Root_state": {
          "base": "aee9805920781706ad4b2cf860160edac21dfdab",
          "branch": "work/f-x331-codex",
          "handoff": "consumed",
          "head": "eb8061e1aa289fb0d5f3e1cd7179f37e71714233",
          "integration_commit": "71b2cb7d",
          "notes": [
            "2026-11-13 registered under Q-S961-INT-41"
          ],
          "owner": null,
          "size": "S",
          "state": "completed",
          "title": "Keep references from outside a template range resolving to its repeated bookmarks",
          "wave": 18,
          "worktree": "/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x331-codex"
        },
        "BACKLOG_done": true,
        "CURRENT_done": true,
        "plan_status": "approved",
        "ancestry": {
          "integration": {
            "commit": "71b2cb7d",
            "ancestor_exit": 0
          },
          "LOCAL": {
            "commit": "891151dac2a92dbace0c6641192fa4652d2ef3f8",
            "ancestor_exit": 0
          }
        }
      },
      "F-X372": {
        "Root_state": {
          "base": "c0f1db58c31ad478c2d190c508b717ea077cb584",
          "branch": "work/f-x372-codex",
          "handoff": "consumed",
          "head": "b1515833ca966adb31a57d2539a62a99732459c8",
          "integration_commit": "9b95019952002e5186a81976b1edab067ab1a0aa",
          "owner": null,
          "size": "S",
          "state": "completed",
          "title": "Align template callback aggregate expectations with original owners",
          "worktree": "/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x372-codex"
        },
        "BACKLOG_done": true,
        "CURRENT_done": true,
        "plan_status": "approved",
        "ancestry": {
          "integration": {
            "commit": "9b95019952002e5186a81976b1edab067ab1a0aa",
            "ancestor_exit": 0
          },
          "LOCAL": {
            "commit": "ebaa730eedd0889d8b811a869187d3f61e70659c",
            "ancestor_exit": 0
          }
        }
      }
    },
    "F-X405_current": {
      "owner": null,
      "size": "M",
      "state": "draft",
      "title": "Preserve current Body ownership through empty nested template results"
    }
  },
  "Root_boundary": "Root must recheck exact actual code/caller applicability and status-policy inputs after the separate F378 integration clean boundary before adoption. No F405 claim/Base or source ancestry is manufactured."
}
```

### Current Source identity rebind during Root integration

This normal author comparison binds the actual current F378-staged bytes separately from the reviewed source epoch. The selected production function regions listed are byte-exact, while the added validator call is explicitly test-only and follows the existing same-parent fixture migration. This is not a new independent review, clean integration claim or implementation success. Root must recheck after its clean boundary.

```json
{
  "authority": "normal author current-source applicability rebind, not an independent implementation review",
  "reviewed_Root_commit": "c6480e2657c1166a3601a82ff5e4231ae691c2d2",
  "current_Root_HEAD": "c6480e2657c1166a3601a82ff5e4231ae691c2d2",
  "files": {
    "crates/rdocx/src/document.rs": {
      "before_sha256": "4b9b30ee7cbdcf93f44ba8106b52a1b0fedfcdaaf3b99d03e0931822e7120322",
      "current_sha256": "24f25134078ff237da47a9a60c7c2a0a6cd836213bf5963074a0710f50daf28c",
      "selected_function_regions": {
        "validate_model_resource_limits": {
          "found_before": true,
          "found_after": true,
          "exact_region_equal": true
        },
        "prepare_current_field_models": {
          "found_before": true,
          "found_after": true,
          "exact_region_equal": true
        },
        "staged_current_output": {
          "found_before": true,
          "found_after": true,
          "exact_region_equal": true
        },
        "prepare_staged_package_in": {
          "found_before": true,
          "found_after": true,
          "exact_region_equal": true
        },
        "layout_for_options": {
          "found_before": true,
          "found_after": true,
          "exact_region_equal": true
        },
        "build_layout_input": {
          "found_before": true,
          "found_after": true,
          "exact_region_equal": true
        },
        "cached_layout": {
          "found_before": true,
          "found_after": true,
          "exact_region_equal": true
        },
        "cached_deterministic_layout": {
          "found_before": true,
          "found_after": true,
          "exact_region_equal": true
        }
      }
    },
    "crates/rdocx/src/field.rs": {
      "before_sha256": "18dbb9201e2f4c4edaa155dee64a9a32cc3db5d4a94a697e8a493011548f5491",
      "current_sha256": "6ab4926016047f3851c32f2593be839d72ac46017e20f3237112a63073d05405",
      "selected_function_regions": {
        "field_story_parts": {
          "found_before": true,
          "found_after": true,
          "exact_region_equal": true
        },
        "preflight_current_field": {
          "found_before": true,
          "found_after": true,
          "exact_region_equal": true
        },
        "prepared_current_field": {
          "found_before": true,
          "found_after": true,
          "exact_region_equal": true
        },
        "apply_updates_to_field": {
          "found_before": true,
          "found_after": true,
          "exact_region_equal": true
        },
        "evaluate_fields_with_policy": {
          "found_before": true,
          "found_after": true,
          "exact_region_equal": true
        }
      }
    },
    "crates/rdocx/src/template.rs": {
      "before_sha256": "04d99262701706c250c4106c9fe7aab27f86d90fb5aa2c7ac9b272245b52d36a",
      "current_sha256": "8b5f105d4a4a8ed815089d9ecaed8b305705411d719f3cbc8b5ab9c1e10956fa",
      "selected_function_regions": {
        "render_grammar": {
          "found_before": true,
          "found_after": true,
          "exact_region_equal": true
        }
      }
    }
  },
  "new_selected_call": "template.rs6102 is under explicit cfg(test) f378_publish_repeated_selected_story_fixture, not an additional shipping preflight edge",
  "requirement": "actual Root clean-boundary recheck before adoption, unchanged design-only status",
  "integration_state": "Current source bytes observed during Root-owned F378 canonical staging, HEAD still records its pre-integration metadata commit. This is not an integrated-F378 ancestry claim. Root clean boundary/recheck remains mandatory.",
  "new_test_helper_migration": "When implementing F405, the newly present cfg(test) f378_publish_repeated_selected_story_fixture uses the already selected independent validator-owned state and consuming numeric-parent template-constructor pattern, without a new API, mechanism or Source permission."
}
```

### Remaining implementation, LOCAL and final inventory

Every implementation/test/current LOCAL/final checkbox remains unticked. No historical test result is promoted by approval. Root may mark only design status under actual policy. The following are still work to perform:

- [ ] Rebind actual worker Base/source/config/callers and acknowledge the adopted canonical contract/instructions before claim/start and source edits.
- [ ] Freeze actual OLD test-only inputs/config/diffs and independently qualify real parser/setup/semantic first frontiers on genuine current public/helper routes.
- [ ] Implement current Body field, every real construction/pattern/Clone/Eq/frame/cache/swap/rollback, root capture/merge/source scope and wrapper content publication without lost metadata.
- [ ] Implement generated geometry/retained contribution/zero/gap paths with actual import/replay/splice/copy/registration/errors unchanged.
- [ ] Implement15-file lower acquisition/parser/writer/context/Math work, separate Body channel, every public contextual surface and actual map/foreign/consumed receipt path.
- [ ] Implement actual Native validator/template/Scoped/glossary/Field/REF/TOC/generated tables/layout/staging/save/reopen roots and their real creator/acceptor lifetimes.
- [ ] Implement whole HTML/Markdown conversion acceptance and detached public Table root, inherited measurement/provenance/nested/trial forwarding, all exact compatibility/docs and work observations.
- [ ] Pass every A1-A12/T1-T12/current LOCAL conjunct, all21 selectors/four configs and affected existing layout/HTML controls with exact artifacts/catalogues/individual actual rows.
- [ ] Qualify default versus mechanical refusal separately, preserve old escaping causes and partial effects, and run independently reviewed isolated sensitivities with exact restored affected GREEN.
- [ ] Complete scoped/strict/static/HLD checks, full different independent implementation microscope and actual integration/source ancestry/provider checkpoint under workflow.
- [ ] Earn original F352 A1-A9 and future F339 A6 composed LOCAL, F338 actual checked textbox A3 and F362 actual provider/terminal obligations at their own real boundaries.
- [ ] Pass final integrated installed/native/Python/WASM/API/Word/schema/hash49/resource/RSS/SemVer/F321/full/release-facing union before final completion/delivery.

All earlier pending final riders and known unrelated debt remain named above, including the original Q865/F355 attribution. No existing direct Source/raw/schema/owner/refusal restriction is removed. No new Source/public quota/TLS/allowance/refund/generated-input credit is created.


## Q-S961-INT-1360, F-X405 prepared plan trailing blank line

The prepared complete approval candidate passes prose and adapter checks but git diff check finds one new blank line at EOF. Root adopts removal of only trailing blank lines, preserving one final newline and every contract byte before that suffix. The canonical plan retains its complete independently reviewed mechanism and design-only approval. No source, acceptance or runtime claim changes. The existing S96.1 F-X405 story owns this formatting finding.


## Q1694, current F407 publication and F381 shared-reader parent closure

This is a NORMAL design-only Base/caller amendment authorized by Root on 2026-11-30. Preserve the entire approved27316698 prefix and its approved status. The additional mechanism below is prospective, UNIMPLEMENTED, UNCOMPILED and UNRUN until a different changed-contract assessment and explicit Root product grant. It is not an independent review, a provider checkpoint or a source/test lease. Every original A1-A12/T1-T12, all21 selectors/four configurations, complete LOCAL, fifteen lower files, layout/Table/HTML/Markdown, five-file HLD work list and final riders remain mandatory. No earlier outcome is relabelled.

### Actual Base and source applicability

The claimed F405 branch is work/f-x405-codex at Base2e83bcc50dbc1c3b9b7c9830cad5c34403da8ffd. The live implementing tree is /Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x405-codex. The plan's older source lines are epoch citations, not current callable availability. Current CT_Body still has only content and sect_pr at lower document.rs14532. Both general nonempty extractors at Native document.rs17557 and17613 retain their empty-body errors. Current replay_program_blocks1703, replay_program2207, both generated factories56583/56613, the three public render methods56100/56105/56119, validator30055, current-field preparation33257, staged package33603, layout/cache builders and the sampled Field preflight/preparation/update regions are byte-exact against their approved source-epoch function regions. All fifteen lower files and selected layout/HTML source files retain their snapshot bytes.

The actual render_grammar2704 region has one changed continuation: template.rs3282 calls candidate.prepare_template_publication(document) instead of candidate.prepare_and_reopen_staged(). Current document.rs33733 first performs the old preparation/reopen, then calls prepared.validate_template_comment_publication(before) at33735. Only afterward do template.rs3283-3285 drop evaluation, commit and return. The second publication caller at template.rs6309 belongs to cfg(test) f378_publish_repeated_selected_story_fixture6102. It is a genuine operation/lineage fixture, not another production caller. Current comments.rs5138 owns the substantive proof. Its first old closure prefix clones before and calls source.flush_to_package(None) at5150. Its selected original/final graph calls5322/5325 can reach the two actual CT_Comments::from_xml branches4743/4745.

The current Root Base has seven production graph calls and thirteen direct graph test calls, without the pending F381 bool or transport call. The separately approved F381 plan b98a3cfb93453d215eb622d941873ada759c1169f0421e5a305cb37f8c42edbe and F407 plan1af92b12f2bd0653eb34e86853282b769cbb22333b2920262e9e5359a122a903 select require_proven_unselected and an eighth production graph call. Their source is not integrated into this Base. No pending F381 result, clean status or ancestry is inferred. Root will integrate that genuinely qualified provider composition before executing the amended F405 consumer. Rebind the actual integrated source, exact signatures and full production/direct-test census before freezing F405 OLD source. This is a composition barrier, not a new completed dependency or a substitute for the exact proposed closure below.

### Exact selected declarations

Current Base declarations have no work operand. In particular comment_owned_graph_at has four explicit operands after self. The approved F381/F407 union has five, ending in require_proven_unselected. The prospective F405 union has six, in this exact order:

```rust
fn comment_owned_graph_at(
    &self,
    owner: &str,
    parsed: Option<&CT_Comments>,
    companion_overrides: Option<&BTreeMap<String, Vec<u8>>>,
    selected: Option<&HashSet<i32>>,
    require_proven_unselected: bool,
    body_work: Option<&rdocx_oxml::document::ParseCaptureWork<'_>>,
) -> Result<CommentOwnership>;

pub(crate) fn prepare_template_publication(
    self, before: &Document,
    body_work: &rdocx_oxml::document::ParseCaptureWork<'_>,
) -> Result<Self>;

pub(crate) fn validate_template_comment_publication(
    &self, before: &Document,
    body_work: &rdocx_oxml::document::ParseCaptureWork<'_>,
) -> Result<()>;

pub(crate) fn flush_to_package_in(
    &mut self,
    template: Option<&mut TemplateMainWriter<'_, '_>>,
    read_receipts: Option<&mut SavePartReadReceipts>,
    body_work: &rdocx_oxml::document::ParseCaptureWork<'_>,
) -> Result<()>;

pub(crate) fn prepare_and_reopen_staged_in(
    self, body_work: &rdocx_oxml::document::ParseCaptureWork<'_>,
) -> Result<Self>;

pub(crate) fn fragment_modern_comment_parts(
    &self, source: &Document, imported: &FragmentCommentImport,
    body_work: Option<&rdocx_oxml::document::ParseCaptureWork<'_>>,
) -> Result<Vec<FragmentModernCommentPart>>;
```

All Result aliases above are the existing Native Result. These are substantive existing-file bodies, not new public APIs or forwarding-only wrappers. Move the actual old preparation/reopen implementation into the selected parent-taking prepare_and_reopen_staged_in core. Its existing no-work-signature facade remains a genuine independent adapter with the already selected Native acquisition and successful finalization, not a callable used to discard an inherited parent. All previously selected active staging continuations use the contextual core. Internal readers/reopens retain the preceding operative contract's same-parent contextual route, never acquire from generated output or call a true independent public opening to renew Body state. This names that existing selected staging migration without weakening its original acquisition, old Result or debug-reference obligations.

The flush core is the existing substantive document.rs34894 body with one mandatory final operand and pub(crate) visibility. Both TemplateMainWriter12513 and SavePartReadReceipts10045 already are pub(crate), so comments.rs can call this real core with inferred None operands. Do not invent a flush bridge or bypass its body. Preserve the existing flush_to_package(read_receipts) independent facade and its genuine root policy. Current direct flush-core calls are document.rs33702,34891,56461 and56700. They respectively receive the enclosing staged parent, the independent facade's owned parent and the actual two Scoped template parents. The ordinary branch at33704 must use this same core with template=None and its supplied parent, instead of re-entering the independent facade. The new proof prefix uses source.flush_to_package_in(None,None,body_work). Those two None values mean no TemplateMainWriter and no SavePartReadReceipts. They never mean no numeric parent or a new independent root.

The pending F381 fragment_modern_comment_parts is substantive comments.rs1287 in its current author tree. Its one call is inside import_fragment_modern_comments at field.rs10763. Keep that import helper's existing nine operands and its actual sole call from import_fragment_content_with_state at field.rs9758. No tenth operand or new context type is needed. At that existing call to fragment_modern_comment_parts, obtain an owned exporter view only from the actually present evaluation.operation, using the already approved prospective body_capture_work. Keep it in a local variable through the graph call. The imported-empty branch obtains no exporter and retains its existing immediate empty result. This can use the already held selected_comment_ids emptiness fact without another traversal. Ordinary General/rich evaluation=None remains an actual independent old reader path and supplies None. A genuinely present evaluation supplies Some(view), regardless of Source/Bytes payload or missing parser/map cursor. No switch on raw equality, map presence or the selected bool chooses a parent.

The exported view retains the existing operation identity Arc and the same moved MODEL or independent Scoped Body mutex. It does not initialize state, finish the parent, acquire from fragment/candidate clones, or enlarge the allowance. Its creation is actual additional handle retention to observe, not an XML read or new account. The short immutable evaluation borrow ends when that owned view is obtained, before later mutable evaluation/operation use. A graph borrow ends when the graph returns. The local handle can then drop without resetting state. The import helper's existing source-part/owner guards, callback and ordinary import prefix stay ordered. The numeric exporter is not a Source getter or producer.

### Complete common-reader call dispositions

The following cites actual F405 Base lines. F381 Source10's corresponding future call identities are the eight-call table in its approved appendix, not guessed offsets in this tree.

| Actual call | selected and parsed operands | Bool in approved union | Body parent in F405 union |
|---|---|---|---|
| comments.rs3459, prepared comment-source snapshot | None, parsed None | false, ignored | None, unchanged independent reader |
| comments.rs4059, strict glossary ownership | None, parsed None | false, ignored | None, unchanged independent reader |
| comments.rs4605, old paragraph publication precheck | None, parsed Some(old) | false, ignored | None, same borrowed-model path with no new parser |
| comments.rs4692, next paragraph publication | None, parsed Some(next), actual updates | false, ignored | None, same borrowed-model path with no new parser |
| comments.rs5087, strict public ownership consumer | None, parsed None | false, ignored | None, unchanged independent reader |
| comments.rs5322, F407 original affected component | Some(actual closure), parsed None | false | Some(the supplied publication parent) |
| comments.rs5325, F407 final affected component | Some(actual closure), parsed None | false | Some(the SAME supplied publication parent) |
| Pending F381 modern transport, current author comments.rs1336 | Some(actual imported IDs), parsed None | true | Some(actual evaluation exporter) when present, otherwise genuine independent None |

All thirteen current direct graph tests at comments.rs8857,8865,8896,8900,8906,8931,8936,8954,8959,8973,8982,8995 and9003 retain their original selected/parsed/override operands and fixed outcomes. Add false and None for their independent legacy calls. Preserve each additional F381 true/false control with its actual bool and an explicit independent None, rather than assuming the old thirteen-call count still describes the post-F381 carrier. New inherited-account tests explicitly pass Some. The single definition and every actual call must migrate together after the integration rebind. There is no overload or default argument.

For nonempty Some(body_work), both current CT_Comments parse branches use the exact already approved CT_Comments::from_xml_with_body_work(xml,body_work) endpoint on the same projected or whole bytes. It is not currently callable in this Base. The lower endpoint preserves all original local parser/admission/error checks but inherits this parent and neither acquires nor finalizes another Body owner. Do not replace either parse with self.comments, skip its real cached Field reconstruction, serialize a model to gain capacity or treat projected bytes as a new XML-root seed. Each actual projected/full definition model, cache, retained blob and copy remains real work at its existing site. Derived models and duplicate visits add no new B_model. Original and final proof calls remain separate actual reads on the same parent.

For body_work=None, keep the original CT_Comments::from_xml path, including parsed overrides and original full-inventory/selected ordering. No new numeric acquisition is inserted at the graph itself. selected=None does not become selective or grant a bypass. Some(empty) retains its existing empty local logical graph before parser/storage, for either bool and either numeric option. It is not a public final acceptance and does not finalize an inherited account. The actual outer root still gates success. Body work never changes require_proven_unselected, identity/physical alias checks, CID/CEX linkage, unknown-unrelated logical positives or the original-versus-final closure sets. Preserve F381's approved selected/selected duplicate deferral and ordered error, true transport refusals, false logical positives, modern legacy absence and strict None results.

### Parent lifetime, actual Results and final publication

At both actual prepare_template_publication callers, retain the operation's already selected exporter before mutable staging and pass its borrow. The original MODEL state has moved into the Scoped identity only once. The cfg(test) repeated fixture uses its real operation and the already selected contextual validator/constructor pattern, not a freshly constructed Field/model account. No Source/Bytes branch supplies a new Body seed.

Within prepare_template_publication, perform contextual old prepare/reopen first, then validate_template_comment_publication(before,body_work), then check the same Body work only after their actual success and before returning the prepared candidate. The caller's actual commit remains later. Do not finalize/drop the owner after preparation and then acquire again for comment validation. A new output gate inside the existing preparation may legitimately prevent the later comment proof from being visited. This does not establish the cause of an unvisited old error.

The proof's before.clone_for_staging remains the same old one shallow staging clone and exact source.flush prefix. That clone is derived input with zero new capacity. Inherited source flush preserves its existing numbering, styles, lower writers, field preparation, source/read-receipt and package effects inside that private candidate. It neither mutates before nor publishes an externally accepted clone on a new failure. Actual old clone/copy/cache and graph work is retained and measured, not made free by a borrowed numeric handle.

Keep validate_template_comment_publication's existing result closure and its template_comment_proof_active(false) failure epilogue after every closure exit. Graph work's existing result/counter epilogue also runs on actual reader failure. Old graph_error mapping remains precisely where it is. A new lower Oxml Body diagnostic is not logical ownership and must pass through that existing mapping unchanged. Do not add a message classifier for new failure or replace F407's current logical mapping policy. Neither proof nor graph helper finalizes an inherited parent on local None/empty/no-decrease success. Do not insert an eager Body finish ahead of the old flush or graph order.

An actually reached old preparation/reopen/comment Result escapes with its exact cause, and no otherwise-successful finalizer replaces Err. A caught Body refusal remains sticky through ordinary optional fallback and the next selected output. When the old chain actually returns Ok, the same parent refuses the prepared candidate before outer commit. Its lower old Field sink, original/map/copy checks and consumed receipt finish remain independent. Actual earlier callbacks and candidate-only effects are observed honestly, with no global rollback or later-error prediction. Fresh independent ordinary operations retain fresh acquisition, while a retry on the same operation cannot renew or clear Body state.

### Discriminating controls, work and source freeze

Extend the existing fx405_first_errors_and_retry and fx405_source_work_and_sticky bodies, not a new selector/module/binary. Preserve existing F407 f407_partial_marker_loss_is_refused_at_the_final_transaction at document.rs62821 as an independent old public refusal source. Its admitted input has counts[1,1,1], moves the end beside the surviving reference, then enabled=false removes only the start. Freeze the exact ordinary old Result before F405 source changes. The fixed expected template ownership category and duplicate-or-unmatched marker cause remain, with unchanged original model/package and held observations. Do not replace that expected cause with a Body error or a broad is_err assertion.

Pair it with its healthy enabled=true topology, the existing F407 conditional111to001 success and both actual public publication callers. Include ordinary None, parsed old/next overrides, false unknown-unrelated logical success, true F381 proven-unselected success/refusals and Some(empty). For inherited graph cases observe one actual parent through both real CT_Comments reader branches, actual selected closure work, no factory inside proof and no parent loss when Source/map/template writer is absent. Mutating only a relevant raw/context slot changes the independent held-input ledger by its exact literal storage, while derived comment models/serialization do not change capacity. Keep the original input model/cache/normalized-blob alternatives in that ledger once per real storage owner/member.

Preserve the existing exact callback and staged-reopen errors in f407_actual_template_comment_proof_work_preserves_protocol_and_failed_attempts at document.rs62854. The real FAIL_NEXT_STAGED_REOPEN path reports PackageLimitExceeded(entry count,0) before the proof, with its flag consumed and proof work0. On the actual reached partial-marker refusal, observe that no successful Body acceptance or commit runs after the old Err. A zero finalizer-call count proves this ordering only, not that an earlier Body refusal occurred.

The new Body-failure partner must separately qualify actual default-bound setup/dispatch/independent B and real sticky refusal using the preceding fixed input protocol. Keep its literal/count unchanged on an unmet premise and report UNQUALIFIED. Lower-owned limit/poison controls remain mechanical, without a public test setter or dependency cfg(test) access. Where a real optional Body refusal and a later old comment error are both reached, assert the exact old Result and honest failure-prefix work. If the next selected source-flush output refuses first, record that actual earlier frontier and leave the comment-tail assertion unvisited. The otherwise-old-success partner must reject final candidate acceptance with the genuine Body cause. Never call an unvisited comment cause an observed precedence result.

Observe actual exporter retention, original/final reader calls, projected model/cache construction, copied/retained source slots, namespace charges, unchanged old sink inputs, proof-active enter/exit, flush completion, reached old error and acceptance/commit calls. No fixed invoice, constant failed-counter surrogate, skipped old read or generated Source registration earns coverage. Meaningful sensitivities drop only this new proof parent, replace its contextual reader by the independent adapter, reseed only the F381 evaluation branch, remove only the final acceptance gate or move it before an actual old error. Each needs its specific same-parent/work/error/publication discriminator and genuine restored source/results under separate grants.

The first bounded OLD source roster remains prospective: fx405_nested_empty_body_keeps_later_copy for both group orders across the three existing public render methods, and fx405_section_and_owner_boundaries for outer A/B/b1 plus the original C/S1/S2 literal oracles. Initial controls must use existing providers and separately classify constructor/setup, semantic guard, publication and save/reopen frontiers. No absent additive API is semantic RED. The graph and comment priority controls above remain full LOCAL obligations even if the first bounded baseline batch contains only the original core/metadata controls.

### Scope, API8, HLD and remaining authority

Add the EXISTING crates/rdocx/src/comments.rs to F405's Native product work list solely for these genuine same-parent proof/common-reader/F381 transport operands and the actual source flush. Existing Native document.rs, field.rs and template.rs already are in scope. The original fifteen lower files are unchanged. No new source file, module, trait, generic, flag, public method or public argument is selected. API8's public surfaces and the existing CT_Body source break remain exactly the prior contract. The newly specified interfaces above are crate-private/private. Existing public Native/Python/layout/render signatures stay unchanged. No Source, quota, receipt, root enrollment or allowance permission is added.

The five HLD files remain the exact impact list. HLD03 states the actual F407 old-finalizer and F381 parent lifetime. HLD04 separates inherited numeric work from logical selection and genuine Source/map authority. HLD10 preserves public methods, exact old comment refusal and the existing new Body compatibility boundaries. HLD12 records actual first-frontier, copied-model/work, None/Some/bool and current integrated-caller qualification. HLD14 describes the complete provider scope and real composition barrier without marking provider completion. Root coordinates owned HLD hunks after actual implementation. No shared tracker/status/HLD update is performed by this appendix.

- [ ] Obtain different changed-contract assessment of this complete appendix and Root adoption before affected product/test source.
- [ ] Integrate the genuinely qualified F381 shared-reader mechanism, then rebind Base, all common callers/direct tests, exact signatures and ordinary/inherited routes before amended F405 OLD freeze.
- [ ] Freeze and independently assess actual test-only OLD inputs/source/configuration, then obtain the serialized baseline native lane. No current Cargo/target access is granted.
- [ ] Implement and qualify the complete original contract plus these bounded current callers, with actual work/error/acceptance controls, sensitivities/restoration, HLD, clean independent implementation microscope and integrated provider ancestry.
- [ ] Retain every original LOCAL/composed/final debt and consumer-owned F338/F352/F362 acceptance. No partial provider completion or previous compile credit.


## Root adoption of Q1719, 2026-11-30

Adopt the following bounded test-only amendment after independent candidate pass1 found no defects or smells and narrow pass2 closed its sole citation nit with zero findings. The immutable Q1721 correction supplies the actual import owner. Worker application and a separately qualified resumed baseline remain pending. Preserve every original provider, configuration and final obligation.

## Q1719, shared regression carrier optional import-parser tests

The actual initial F405 OLD baseline reached default all-targets CHECK0, then the approved no-default-features regression build failed with43 compiler diagnostics before any catalogue or body. All43 belong to four preexisting parser-dependent tests, not the appended F405 rows: markdown_line_endings_and_delimiter_rows_keep_document_text, markdown_emphasis_reads_as_emphasis_beside_every_neighbour, markdown_adjacent_code_runs_read_as_written, and fx349_markdown_literal_and_positional_tabs_keep_exact_counts_and_order. Optional pulldown_cmark, public HtmlReadResult and Document::from_markdown are absent when html-import is disabled. This compile frontier is not semantic RED.

The selected correction is one existing-policy #[cfg(feature = "html-import")] item attribute on each of these four tests. Preserve every prior attribute, body, fixture, literal, assertion and function name byte-for-byte. No other test is excluded. The complete F405 two-selector thirty-row bank and all original21 selectors/four configurations remain unchanged. Default and all-features configurations enable html-import and still include these exact four tests. The later all-features/final acceptance must retain their full bodies and differential oracles.

Retain --no-default-features for the approved regression and integration carriers. Do not add --features html-import, switch to default features, enable render/system-fonts or alter production APIs/dependencies merely to compile these optional-oracle tests. The earlier alternative flag recommendation was not adopted. This is bounded test assembly under an existing optional feature policy, not a provider mechanism or resource-budget change.

Keep the actual failed Source1/four-child capture immutable. Before applying the four attributes require genuine independent candidate assessment, then freeze and assess the applied source before any separately authorized resumed baseline. Existing actual version/default-CHECK results retain their exact source/configuration identities and may be consumed only with explicit applicability. No automatic retry, leftover binary, skipped F405 row or arbitrary101 qualifies semantic RED. All original LOCAL/provider/composed/HLD/scoped/final obligations remain pending at their actual boundaries.


## Q1731 current legacy context initializer census

Normal bounded current-caller amendment, 2026-12-01. Preserve the complete approved9b6b706d prefix and every A1-A12/T1-T12, all21 selectors/four configurations, complete LOCAL, current shared Body accounting, five-file HLD impact and final riders. This appendix is prospective and UNIMPLEMENTED/UNCOMPILED/UNRUN. A different changed-contract assessment and separate Root implementation grant must precede the six newly named edits. Other already approved work may continue.

The actual claimed Base source has eighteen PropertyReplayContext initializer expressions, not only the twelve listed at the earlier census. In addition to the unchanged five paragraph_properties, four document and three run_properties callers, styles.rs has five current legacy constructors at4885/5391/5509/8286/12399, and borders.rs has one at355. These six existing callers are present before F405's context migration. They must remain callable when the approved capture field is added to the existing private context.

Extend the actual lower migration union from fifteen to seventeen EXISTING files solely by crates/rdocx-oxml/src/styles.rs and crates/rdocx-oxml/src/borders.rs. Add capture: None to exactly those six legacy initializer expressions. Preserve all existing role, original source context, foreign Word namespace, emission, style observation, border behavior, fallibility, writer order and error operands. These are existing nonaccounted adapters. No supplied active capture is erased, no account is created or borrowed, and no Source/map/output ledger grants an account. The active recursive Body callers continue forwarding the same genuine parent under the existing contract.

This is a narrow exception to the earlier storage-collection statement that borders.rs needs no edits. Its public property/border fields remain observed by the approved central held-model fold. No private storage collector or new substantive publication mechanism is added to styles.rs or borders.rs. The previous twelve selected context sites remain mandatory, giving eighteen actual initializers total.

No new source file, module, trait, generic, feature flag, public signature, capability, permission or allowance is introduced. The existing public Body storage compatibility disclosure remains the same. Existing HLD files remain the exact declared five, with no new HLD file. The ordinary intermediate check must cover current callers. The eventual full working review and scoped gate must include these six exact initializer edits and verify that every accounted caller retains Some while these legacy callers retain None. This amendment supplies no runtime, behavior, provider or completion credit.


## Q1733 complete private Body account handoff

Normal bounded private-call amendment, 2026-12-01. Preserve the entire approved c3a69e0e prefix, all A1-A12/T1-T12, current seventeen-file lower scope, full LOCAL, all21 selectors/four configurations, five-file HLD impact and final riders. The additional operand below remains UNIMPLEMENTED/UNCOMPILED/UNRUN until different changed-contract assessment and a separate Root grant. Other approved work continues.

The current substantive CT_Body::write_marked has six operands including self: self, writer, mode, mark, optional old WordOperationWork and optional actual emitted parent snapshot. It creates its BodyPublicationContext after preparing the real root. Add a final capture: Option<&ParseCaptureWork<'_>> operand, making seven including self, and forward that exact genuine separate account into root_start and the existing grouped BodyPublicationContext for all children and final section. Preserve the old model-admission prefix, physical Body opening, omission, marks, scope installation/restoration and error order. A supplied account must not become None or be replaced by an output ledger. No eighth operand or new wrapper/context type is introduced.

There are exactly two current Body::write_marked call sites: standalone CT_Body::to_xml and the substantive CT_Document::write_part_contents. The old third glossary envelope call has already been removed in favor of the approved content-loop path and is not a current caller. Contextual CT_Document::to_xml_with_body_work shares that existing document writer, rather than creating a duplicated Body call.

Add the corresponding final optional capture operand to existing private CT_Document::write_part_contents, preserving its old optional WordOperationWork separately. Its three current callers are the ordinary document whole/frame writer and two existing scoped/model returned-source producers. Each caller forwards its real account selected by the already approved independent MODEL or scoped/parent entry contract. The standalone Body and document entry frontiers still acquire/finalize their genuine independent model account at the previously selected old-prefix position. Scoped/contextual entries retain their actual parent. None is never sufficient to manufacture Source, infer a parent from a map/emission, bypass a sticky failure or silently route an active caller through a legacy surface. No new acquisition pass, validation pass or changed old Result priority is authorized by this signature correction.

This supersedes only the earlier private write_marked signature's missing capture handoff. The grouped descendant BodyPublicationContext and PropertyReplayContext stay exactly the selected shared-parent interfaces. Existing public methods and the already approved contextual public signature table are unchanged. No new source file, module, trait, generic, feature, public method, quota or capability is added. Full caller review, actual default lower/upper typechecks and original LOCAL qualification must establish the complete handoff. This amendment supplies no semantic, provider or completion credit.


## Q1735 retain independent document ownership through final output

Normal bounded private lifetime refinement, 2026-12-01. Preserve the full approved e02b77a3 prefix and all original full implementation and acceptance obligations. This refinement remains UNIMPLEMENTED/UNCOMPILED/UNRUN until different changed-contract assessment and explicit Root grant. Q1733's approved optional input forwarding and other approved work may continue.

The existing CT_Document::write_part_contents owns the old validate_resource_limits and root_binding_scope prefixes. The ordinary write_part caller performs the later declare_w14_on_part_root step and final Vec acceptance. Acquiring independent MODEL state in write_part before invoking that core would move ahead of the old checks or duplicate them. Finishing the state inside write_part_contents would finish before a still-fallible old output step.

Select an owned optional return from the existing substantive write_part_contents: Result<Option<ParseCaptureWork<'static>>> instead of Result<()>. No tuple containing an unused unit or new handoff wrapper is added. For the genuine independent document entry, acquire the already approved whole-document MODEL account once after those old prefix checks, forward its borrowed view through Body and descendants, then return that same owned account after successful core emission. The owned variant retains only its existing numeric Mutex state and no input/model borrow. All temporary acquisition borrows and frontier storage drop before emission under the existing contract.

The existing write_part keeps that owner through its old frame/mark handling, w14 declaration and final output construction. An old output Result error wins unchanged. Only after successful final output acceptance does its existing outer adapter check finish on the same retained owner. No second acquisition, reseed, allowance, parent replacement or prematurely successful finalizer is introduced.

The two existing scoped/model returned-source callers pass their genuine Some parent and receive None as the owned return. They acquire no new document owner and do not finalize their inherited operation there. Contextual CT_Document::to_xml_with_body_work likewise shares the existing substantive path with its actual Some parent. Ownership remains with the already selected outer contextual/scoped boundary. The independent-return option contains only newly owned independent state, never a borrowed or scoped parent retyped as static.

This is one private return refinement and its actual caller consumption, not a new public API or serialization path. Q1733's input operands, grouped descendant contexts, all old checks and Result order remain. The ordinary document to_xml, to_xml_with_body_spans and body_frame_xml share write_part and keep one complete ownership lifetime. Whole working review and actual lower/upper typechecks must establish the lifetime and old-error priority, with original sticky, spent, finalizer, frame and held-state LOCAL controls. No semantic or provider credit follows from this contract refinement.


## Q1738 current Ruby writer context transport

Normal bounded existing-caller amendment, 2026-12-01. Preserve the complete approved64b0044a prefix and full original A1-A12/T1-T12, all21 selectors/four configurations, complete LOCAL, five-file HLD impact and final riders. This amendment remains UNIMPLEMENTED/UNCOMPILED/UNRUN until different changed-contract assessment and explicit Root grant. Other approved migration continues.

The actual existing Ruby annotation writer is a current Run caller. CT_Ruby::write_start at ruby.rs540 forwards its role, source context and emission to private CT_RubyPr::to_xml at226 and annotation Runs at566. CT_Ruby::write_end at579 publishes its retained raw vector. The existing paragraph producer invokes start once and end at both transition/tail sites, currently text.rs23730 and23469/23761. Those paths must receive the same Body parent and original/destination context as surrounding paragraph content.

Extend the lower union from seventeen to eighteen EXISTING files solely by crates/rdocx-oxml/src/ruby.rs for this transport. The earlier no-ruby-edit statement concerned central held-storage collection, which remains unchanged. Do not add another storage collector, traversal or Ruby parser.

Replace the existing private CT_RubyPr::to_xml role/source_context/emission tuple with a borrowed PropertyReplayContext. Replace the same tuple in existing crate-private CT_Ruby::write_start and write_end with that shared context. Their existing writer and return types remain, including the substantive RootBindingScope returned by start. The paragraph passes its current context at all three real calls. No new public signature, forwarding wrapper, context type or eighth Run argument is introduced.

CT_RubyPr and Ruby raw loops use the approved contextual retained-raw path with the same actual capture, original declarations and real emitted destination. Preserve original local shadows, actual retained-vector canonical namespace contract and exact nondeclaration payload. Any available raw map is the actual current map, never inferred from text, source role or output identity. Annotation Runs receive the approved existing-template-capture plus Body-parent grouping: their preexisting old template-capture operand remains None, while the actual surrounding Body parent is forwarded. Do not create an independent model account per annotation Run or clear a supplied parent. Base Runs remain written by the existing paragraph between start and end.

Preserve schema child order, generated Word names, the Source versus Publication policies, actual emitted scope lifetime, closing-prefix policy, old Result order, annotation/base ownership and both actual Vec and tracked output consumers. Ordinary legacy contexts with no parent retain their existing semantics. No Source role switch, parser, checked getter, map permission, allowance, callback or new public Ruby behavior is selected. The full caller review and lower/upper typechecks must cover this chain, with actual same-parent namespace/raw-map/sticky controls in the original LOCAL. Existing public Ruby fields/base_range and all other API8 contracts remain unchanged.


## Q1757, Q1758, Q1759 and Q1761 selected save continuation adoption

Root INT adopts the composite selected contract after genuine independent contract pass4 returned zero defects, smells and nitpicks. The complete preceding582935-byte plan89645 remains unchanged. Original proposal and amendments remain immutable. Later amendments refine earlier terminal classifications and candidate multiplicities. The current source-derived candidates are1084 main reads for C2 and414 frame writes for C6, both unqualified until actual branch and multiplicity assertions pass. No arbitrary failure, setup failure or previous Source13 transport qualifies semantic RED. Future OLD/GREEN retains one completed transport and fixed fixture, varying only comparison policy.

The scope explicitly includes existing Native building_block.rs and the lower namespace, Inline, Anchor, marked-span and bookmark companions below, alongside already approved files. No new implementation source file, module, crate, trait or flag is authorized. Existing properties.rs and comparison.rs remain reserved for F387. Existing HLD03/04/10/12/14 impact, complete LOCAL, A1-A12/T1-T12, all21 selectors/four configurations, lifecycle and final gates remain binding. These are additive selected continuation obligations, not provider completion or permission to omit nonselected full-feature work.

Independent review: .claude/reviews/F-X405-Q1757-debug-reference-contract-pass-4.md. The selected worker must acknowledge this canonical revision before affected Rust edits. Runtime requires a separate bounded compiler-lane grant.

### Adopted normative material: HANDOVER.md

# F405 Q1757 bounded refusal-witness ruling

Prospective ruling only. Source13 review has2D0S0N and actual ordinary CHECK101 has three test-call errors, not semantic RED. Q1756 alone is now corrected at the three independent direct-core tests by adding explicit None. Q1757 shipping logic remains unchanged. No runtime occurred in this phase.

## Exact API and ownership

Add one additive, doc-hidden numeric-work method in existing lower document.rs:

```rust
impl ParseCaptureWork<'_> {
    pub fn check_refusal(&self) -> Result<()>;
}
```

Move the existing finish mutex-read/refused/poison interpretation into this substantive method. Existing finish delegates to that unchanged interpretation as its old success boundary. The new method borrows the actual owner, takes the same mutex, reads refusal or poison, and releases it. It neither finishes an operation nor clears, spends, reserves, clones, moves or renews state. Clear returns Ok. Sticky returns the existing Body exceeded cause. Poison returns the existing unavailable cause without accessing poisoned counters. No error-message classification, new state, Source permission, capacity getter, public counter or new type is selected. Native debug comparison and existing finish are the two actual consumers. Disclose this additive work-status API in HLD10 alongside the existing F405 work API.

Actual status attempts and their reached sticky/poison branches are observed in existing lower test observation material. Any constructed error string has its real length/capacity accounted as such, not zero. No BTreeMap allocator capacity fiction or quota change. None callers make no new status read.

## Exact comparison policy

The existing contextual reopen33987 runs first. Immediately snapshot check_refusal when capture is Some. Always run the existing ZIP reference33991 afterward using that SAME parent and old diagnostic-counter suppression. Snapshot again. Store these status Results without propagating either over a primary Err. Never use finish as a status witness.

When both snapshots are clear, preserve all old semantic assertions: model, identifiers, package identity and saved-output comparison at10589-10605. None retains the original unconditional comparison. A real old Ok/Err, unequal old errors or unequal models under clear status must still panic through the existing oracle. Refusal is not permission to call different models equal.

When either snapshot is refused/unavailable, the sequential Results are resource-incomparable. Do not execute an Ok/Err equivalence panic or compare unequal error strings as if they proved semantic disagreement. The reference still ran and every reached debit remains charged. If the primary Result is Err, return that exact primary Err, whether old or Body, with no success finalizer. If primary is Ok, return the actual same-parent check_refusal error before accepting its candidate. This covers a reference-only refusal, a caught primary refusal and poison. No synthesized Ok, blind None, error-text lookup or inference from XML is allowed.

The old helper's saved-output subcomparison is a real further producer, not a free oracle. When both reads return Ok, retain its two old clone/save calls in their existing order even if a previous status became nonclear. Use the approved parent-taking Native save/preparation/reopen cores on that same parent. Snapshot around those producers too. Compare saved Results only while those stage snapshots are clear. Otherwise apply the same primary-read-Err priority or ordinary refusal-before-primary-Ok acceptance. Keep earlier model/identifier assertions before the saved calls when comparable. Do not skip a late producer merely because status was nonclear.

This requires the already approved private to_bytes_in(parent) and staged-output continuation closure, preserving their existing typed validation, comment-read catch, preparation, ZIP-write, error and install order. It adds no public Native method. Actual no-parent entry acquires at its old validator seam and retains that owner through ZIP success and install. Inherited debug save acquires/finalizes nowhere. Remaining unrelated Field/layout/flush callers are still full F405 debt, not claimed fixed by this ruling.

## Directed case index and source arithmetic

C1: Lower status purity in existing document tests. Reuse the real admitted SDT namespace producer from17065-17092. Exercise a clear status repeatedly, then exhaust through actual parser/namespace output, not a numeric debit setter. Assert unchanged spending across status reads, actual sticky error afterward and an independent fresh owner still healthy. Existing private test access may inspect the real state. Poison partner uses the existing lower mutex-poison pattern. No public test hook.

C2: Native reference-only refusal in existing document tests. Use a valid saved SDT-bearing document whose unchanged parsed main is genuinely kept on the in-memory route32740. Independently sum that finite fixture's actual held raw/context slots and OPC Arc slots as B, before derived serialization. The approved model limit is L=B*(W_NS.len()+64), not output length. Reuse actual same-input contextual SDT reads with declaration demand D=98 from Source12. Execute floor(L/D) successful producer reads, checking each typed result. This leaves less than D without prior refusal. Primary kept read is Ok. The ZIP reference must reach its additional real SDT demand and refuse ordinarily without panic. If setup cannot prove those exact branches and arithmetic statically, retain the case unqualified and correct the fixture material before runtime, never adjust a quota.

C3: Healthy shared-parent counterpart leaves enough source-derived room for both reads and saves, checks the existing semantic comparison and final acceptance.

C4: Both current duplicate-bookmark paths98273/98292 and numbering-restoration path98908 retain their original independent None, inputs and assertions. Add a primary old-error plus later reference refusal partner and require exact primary error retention.

C5: A direct debug-helper mismatch between genuinely different Document models with clear actual parent must still panic at the original model assertion. This is an oracle discriminator, not a claim that such disagreement is produced normally.

C6: Saved-output phase refusal uses the same finite fixture and independently derived residual room so reads pass before an actual contextual save crosses the limit. Both save calls still execute their reached prefixes. No arbitrary refusal hook, allowance override or generated-input reseed.

All cases are prospective. Original thirty rows, Source12 three GREEN controls, Source13 old test assertions and prior failed capsules remain immutable. No Q1757 code or execution is authorized by this packet.

### Adopted normative material: Q1758-Q1759-AMENDMENT1.md

# Q1758 and Q1759 concrete debug save continuation

NORMAL prospective prose amendment only. Preserve the original three-member d3c95bb5 packet and independent pass1 unchanged. The old broad F405 owner mandate does not already specify a callable named to_bytes_in. The exact private mechanism below is newly proposed under Q1758. This material grants no source or execution permission and does not claim Q1759 fully closed.

## Exact ownership and callable boundary

API-CALLERS-AMENDMENT1.json is the concrete signature and actual occurrence index for this amendment. Native Result means the existing crate Result and Capture means the existing lower ParseCaptureWork. All new methods live in existing files. No new type, crate, module, trait, feature or public Native save API is selected.

Public to_bytes retains its signature and selects to_bytes_in(None). The substantive new private to_bytes_in(&mut self,parent:Option<&Capture>) -> Result<Vec<u8>> first executes validate_model_resource_limits_in(parent,Staging) at the original typed-validation seam. A returned owned state exists only for None. It selects the borrowed parent or that owned state once, then retains it through staging, conditional normalized reopen, ZIP write, namespace success check and normalized model install. Every old escaping Err returns directly. On successful ZIP output, owned.finish precedes installation. A borrowed caller checks check_refusal before accepting or installing but never finishes or acquires. A failed success check drops candidate/output and preserves live self.

staged_current_output_in(&self,receipts,capture:&Capture) -> Result<(Self,bool)> contains the old clone, prepare and retained-package bookkeeping. It does not run a second validator. to_bytes_in has already performed the actual old validator once. The existing staged_current_output adapter performs its existing independent validator, selects its returned owned work, invokes this substantive borrowed core, checks owned success and returns its stage. Its other legacy consumers remain explicitly None contexts in the occurrence index, with outer public-save/F405 lifetime debt preserved. This bounded adoption does not proclaim those independent facade lifetimes fully migrated or provider-complete.

prepare_staged_output_in(&mut self,receipts,capture:&Capture) -> Result<bool> contains the old comment-part parse and .ok() comparison before prepare_staged_package_in(None,receipts,Some(capture)). Use CT_Comments::from_xml_with_body_work for that same reached byte input, retaining .ok(), comment-dirty update order and old error behavior. A swallowed Body refusal remains sticky for the real enclosing success boundary. All actual capture-taking staging branches call the substantive core. Existing prepare_staged_output remains the independent entry, acquiring at its old validation/operation seam and checking its owned stage only. It is not used by the inherited debug save.

If normalized is false, to_bytes_in skips reopen exactly as before, then writes ZIP, checks the same owner and returns without replacing live self. If true, it calls reopen_prepared_staged_with_limits_in(UNBOUNDED,Some(capture)), then ZIP write, success check and the old assignment. No result is installed before those operations succeed. The lower readers, partial-note catch, package limits, old identifier checks and actual install/carry calls keep their original ordering. No derived ZIP/XML buffer creates a new account.

## Reached writer and parser propagation

The signature extensions and current caller lines are pinned in API-CALLERS-AMENDMENT1.json. Contextual staging forwards Some through the actual flush-numbering/main-flush/canonicalization/serialization chain. Ordinary adapters and unrelated existing calls explicitly retain None pending their own full F405 migration. Within this selected chain, a substantive helper cannot delegate back through a None facade.

Specifically retain the parent through canonicalize_drawing_ids and its cold canonicalize_all_drawing_ids, opaque_relationship_ids_from_serialized_story, opened_main_still_serializes, serialized_main_part_matches, canonical_source_in, main_part_xml_in, serialized_main_part_in/with_scans, MainPartBlocks::serialize_in/assemble_in and writer_bytes_match. Preserve old .ok()/fallback/refusal order. Real old parser calls in these paths use their already approved contextual CT_Document endpoint on the same bytes. Actual opening writer-proof production at Source13 document.rs32998 also calls serialize_in with its existing capture operand. A kept main model does not make that production disappear.

Add two explicit doc-hidden lower methods in existing document.rs: CT_Document::body_frame_xml_with_body_work(&self,&Capture) -> Result<(Vec<u8>,Vec<u8>) and body_item_xml_with_body_work(&self,&BodyContent,&Capture) -> Result<Vec<u8>>. These are concrete newly proposed additive signatures, not claims that the original public table named them. The frame shares actual write_part(Frame,None,Some(parent)). The item shares existing write_body_item_in, adding its optional parent operand, carrying it into the real BodyPublicationContext and reached PropertyReplayContext/child writers. Its synthetic Body start is scope preparation, not emitted output and not a namespace invoice. Existing ordinary frame/item/ancestor signatures remain. The full-document fallback calls existing to_xml_with_body_work. Cache success may reuse a moved record, but every writer actually called during cache testing is charged. No additional writer is invoked to measure work or fill a receipt.

The saved-output closure must preserve the actual code path through every reached helper above. A source rebind that reveals an additional reached noncontextual writer/parser is a concrete remaining migration item, not permission to leave None in the inherited chain. No current test grants completion of unseen paths. The complete source occurrence index is rechecked at implementation Base before edits.

## Status and comparison return policy

check_refusal retains the original proposed status semantics. Add private status_attempts, status_clear, status_refused, status_unavailable, status_error_bytes and status_error_capacity_bytes to existing HeldModelObservation and its explicit const initializer at lower1564. Its derive Default, existing resets and C1 reads cover all new fields. Keep old observe indexes0 to10 unchanged. Observe status at actual incurrence, release the state guard before observation callbacks, and count the real constructed InvalidValue String length/capacity only when allocated. Poison does not inspect inner counters. No public numerical capacity getter, allowance mutation or new quota is added.

Existing assert_same_reopen becomes a substantive Result<()> helper taking the two borrowed read Results, optional parent and the two already captured status Results. The outer reopen runs primary, snapshots status, always runs reference on the same account, snapshots again and calls the helper before returning the original primary Result. A helper resource Err is permitted only when primary was Ok. A primary Err is returned by its owning caller unchanged, never replaced by a status Err.

None preserves the old unconditional oracle and makes no status calls. With clear initial statuses, retain model, identifiers and package assertions in their original order. When both reads are Ok, evaluate both actual saved clones/calls in the original order even if status is already nonclear. Each call is to_bytes_in(Some(parent)), with fresh status snapshots immediately before and after each real save. Keep old diagnostic-counter suppression, which does not pause Body work. Compare saved Result strings/bytes only when all relevant snapshots are clear. Otherwise retain the earliest actual nonclear status Result for primary-Ok refusal, without declaring models/results equal. Primary old Err takes precedence. No error-string classification decides resource status. Captured status errors are owned Results, not reconstructed causes or cloned capacity.

## Finite design-validation material and limits

FINITE-CASES-AMENDMENT1.json seals exact literals, slot arithmetic, expected branches, named first assertions and the ordinary qualification protocol. C2 has344-byte Body-local q/x SDT input. Its finite predicted slots are120+90+147+147+11+344=859 and L106516. The actual direct Source12 positive remains a distinct cursorNone observation. The full contextual Document cursorSome path must prove its own typed SDT and declaration demand.

The old 1086-read/88-room calculation is only a candidate Source13 reader-only profile. It does not qualify a complete writer transport. The opening factory at32998 calls MainPartBlocks::serialize even after kept selection, and assemble_in13199 emits a frame. writer_bytes_match12949 emits another frame before its eligibility test. With the new parent transport, those are real namespace work. The candidate complete-transport C2 therefore uses1085 lower contextual full-main reads, leaving186 before a predicted primary frame98 and reference insertion98. Do not mix the profiles and call that unchanged-fixture RED/GREEN.

C6 is a distinct finite empty-Body literal211 bytes, the same actual q/x Body record120, B331 and L41044. Its proposed416 actual contextual frame writes spend40768, leaving276. If primary/reference each execute exactly one opening frame98, both reads succeed with80 left. The old saved clone30471 is actually cold: it clears parsed, block records and scans. Its canonicalize_all_drawing_ids31697 reaches canonical_source and the first real empty-content assemble frame. The actual root writer text.rs1937 reserves q71 first and x27 second. Thus the candidate first save reaches q success then x refusal, not a single guessed98-byte reader reservation. Later save still executes its real prefix on the sticky account.

These exact profiles still require ordinary source-bound design-validation. Setup must use actual ZIP opening, preserve no mutations after it, establish read_from_bytes, initialized matching main model, absent carried frame/block state and exact literal/held slots. Calling the actual prepared-reopen core directly on that already valid unchanged opened package avoids an unnecessary second preparation stage. Both healthy reads/saves and old-error/None controls remain. Complete opening/install multiplicity, full parent propagation and the first positive save prefix must be confirmed before the fixture earns semantic credit.

Root may separately authorize authoring these finite ordinary tests in the existing Native document carrier, compiling and running them at a pinned source before the full policy is adopted. No such permission is implied here. Any setup or producer discrepancy remains an explicit unqualified frontier. Only an intended late unconditional-oracle panic, on a frozen complete-transport baseline with unchanged fixture, qualifies semantic RED. Arbitrary101, early Body refusal or a passing constructor is not RED. Never adjust the allowance, use a debit setter, learn an output constant, skip a reference/save, acquire from generated output or change a fixture to match observation.

Q1758 now has concrete proposed callable/owner/caller/work boundaries for different-agent assessment. Q1759 has finite ordinary experiments and more precise unresolved branch obligations, not claimed closed runtime material. The original status policy, old test assertions, original failed captures, no-Source distinction and all full F405/LOCAL/HLD/scoped/final gates remain unchanged. End of normal prose phase.

### Adopted normative material: Q1758-Q1761-AMENDMENT2.md

# Q1758 and Q1761 complete selected-save continuation amendment2

NORMAL prose remediation following independent pass2. Q1758 has survived two contract closures, so Root INT is the escalation recipient and this design author owns the transitive reconciliation. Preserve the original packet, amendment1 and both reviews unchanged. No production code, test body, helper, progress, sole plan or runtime change accompanies this material. Q1759 missing-literal closure remains prospective, with ordinary qualification still mandatory.

## One complete selected continuation

TRANSITIVE-AMENDMENT2.json is the finite carrier, endpoint, edge, exit and newly required caller index. It supersedes amendment1's discovery caveat for this selected save continuation. It retains the earlier exact to_bytes_in, staged_current_output_in and prepare_staged_output_in interfaces and ownership rules. Every named existing carrier appends the same optional borrowed Capture parameter without altering its other arguments or return. Selected calls pass Some throughout. Ordinary public compatibility calls explicitly select None only at their genuine independent entry, never inside the selected chain.

The root remains to_bytes_in: old typed validation first, one independent acquisition only for None, borrowed staging then normalized optional reopen then ZIP write, actual success check and old conditional live install. Owned work finishes once after successful output and before install. Borrowed work neither acquires nor finishes. All old escaping errors preserve priority. Template/source role and numeric context are separate operands. In particular, template=None plus parent=Some is the normal contextual debug-save case.

The previously omitted selector is fully included: canonicalize_drawing_ids -> unchanged_main_part -> opened_main_still_serializes plus the actual lazy unchanged_main_part_checks -> opaque_relationship_ids_from_serialized_story and canonical_source_in -> serialized main proof. Both selector and cache-miss closure carry the parent. Cache hits do no fictitious work. No captured parent is stored in Parsed, MainPartBlocks, BodyBlockScan or a OnceLock result. The parent is borrowed only during actual old initialization.

Both primary canonicalization routes retain context. The kept route canonicalizes related stories and image parts. The full route also reaches main_story_relationship_ids, canonical_source, nested-story relationship remap and retained/readback block paths. Each indirect writer or typed parser is connected through the exact named carriers and cache helpers in the index, including source_blocks, producer_source_blocks, source_blocks_in, proved_document, proved_document_matches, edited tail parsing, qualify_document_children, read_child/read_source_child and the scoped normalization helpers. Existing .ok(), Boolean/Option fallback and qualification order remain unchanged. A caught Body failure stays sticky through the real outer success check, never becoming successful empty proof.

Opening and install are part of this same closure. Parsed::main_document's actually executed lazy fallback receives the optional parent. The in-memory and ZIP factories retain it for main/note/comment reads, actual opening serialization proof and carried-scan/block installation. MainPartBlocks::assemble_in emits a frame and then calls prove_empty_body_frame. That latter helper parses the shell and serializes it again. Both are real old operations with the same parent. writer_bytes_match also emits its frame before checking eligibility. None of those writer executions is replaced by a free cache fact or hidden behind the ordinary facade.

## Conditional related-story paths

prepare_staged_package_in passes its Some capture directly into flush_dirty_related_story_models_in, refresh_related_story_caches_in and flush_to_package_in even with template=None. Their ordinary facade calls are not used on this route. Dirty notes preserve their existing existing-part parse, additive clone/write, append, install and dirty-reset order. Dirty comments preserve their existing clone/namespace-close/write/install/relationship order. Refresh preserves actual part selection, template source fallback, old reader errors and dirty reset after success. Optional header/footer loads in ensure_referenced_hyperlink_style and its endnote read receive the same parent while preserving their old root filter and .ok()/Ok-pattern catches.

The opening glossary selector is explicitly included. Existing crates/rdocx/src/building_block.rs is added to the F405 implementation file scope for the optional-parent extension of load_glossary. All old relationship uniqueness, target, missing-part and content-type checks run before its same actual CT_GlossaryDocument contextual read. No new file/module or new selector algorithm is added. Nonselected callers pass None.

Already approved lower comments, notes, glossary and paragraph writer companions must actually be implemented before these calls are qualified. They are not all callable in the pinned images. This amendment states their exact signatures in the index rather than assuming they exist. The required additional lower companions are explicit new additive surface: contextual marked Body spans, direct Inline/Anchor writes and content-fragment namespace closure. The earlier proposed frame/item/status APIs retain their exact signatures. The Anchor/Inline companions share the existing substantive drawing writer cores with an optional parent, preserving raw passthrough and reached nested Body paths. The namespace companion shares FragmentNamespaceClosure's existing read/write, preserving old read errors before charging its actual inserted declarations.

Real typed story drawing closure still runs the original authored-only Inline/Anchor writer then actual namespace closure, with no second serializer or getter. The one-note fragment keeps its original clone, notes writer, owner scan and closure. Note append/removal and raw metadata scanners remain terminals where they only select/copy existing bytes or remove declarations. Native namespace replay carries the parent to the actual missing-attribute output producer, after its old selection/error work. It charges precisely the declarations it adds, with no output-length guess, refund or new allowance. Existing scoped output reservation remains a distinct unit, not a duplicate Body namespace invoice.

The terminal list distinguishes pure OPC/identifier/raw scanners and non-Body scalar/property part serializers from the typed Word owner and namespace-output endpoints. It specifically does not hide load_header_footer, glossary, note/comment or cache typed parses as metadata work. Every known reached helper between the selected roots and these endpoints is named in the graph. A source rebind checks this fixed edge inventory, not a license to defer another visible None seam.

## Q1761 secondary canonicalization oracle

SECONDARY-ORACLE-AMENDMENT2.json defines the exact helper signature, stage order and cases. canonicalize_drawing_ids retains the primary result, reads actual status, always executes its existing full canonicalization reference on the same parent, reads status again and calls refusal-aware assert_same_canonicalization before returning the owned primary result. The proof-off guard and old diagnostic suppression retain their old extents. Suppression never pauses Body namespace accounting or the six status observations.

With None, all old assertions and ordinary writers remain, with no new status read. With Some and clear stage statuses, preserve the old Result variant/error-string check and model equality first. A genuine clear-state mismatch still panics at the old stage. When the old model check short-circuits on a clear mismatch, no later writer is invented. When resource state is incomparable, do not treat it as equality or panic about non-equivalent remaining allowance. Both actual lower document serialization attempts still execute in their original document-then-full order, each with before/after status snapshots and the same parent.

Only with clear relevant snapshots compare the same old .ok() serialization results, then package and identifiers in their old order. Do not turn the old .ok() comparison into a new serialization-error-string policy. If primary canonicalization was Err, a later status failure never replaces it. The helper returns success to let its caller return that exact primary Err. If primary was Ok, any actual nonclear snapshot supplies the ordinary refusal/unavailable error before acceptance. It uses the real captured status result, not error-message matching, a refreshed account, synthetic success or suppressed charge. This is the same selected principle as the outer reopen oracle, applied to a distinct actual producer chain.

## Work, ordinary cases and boundaries

The original six private status units and their complete initializer/default/reset/read duties remain. Every added secondary status call uses the same actual mechanism, including real refusal String bytes/capacity. Cache misses, failed prefixes, repeat serializers and namespace additions keep their actual old work and same-parent namespace charges. No parser/writer is replayed to recover counters and no output is used to acquire input capacity.

C1-C6 original literals, B sums and profiles remain immutable prospective material. PROFILE-AMENDMENT2.json adds distinct source-derived multiplicity refinements. The additional prove_empty_body_frame parser and full writer explain why one frame per open was insufficient as a complete assertion. C2's1084 and C6's414 candidates retain the same344/211-byte literals and B859/B331. They are new unrun profiles, not corrections to a recorded runtime result. The exact total prefix, cache path and secondary-oracle visits still require the finite ordinary first assertions before semantic credit. A failed setup or early producer is unqualified, never semantic RED.

The secondary healthy/refusal/clear-mismatch cases and conditional related-story coverage use existing Native document carriers named in the index, preserving their existing inputs and assertions. They add no test binary, quota setter, private controller, probe environment or new Source authority. A real primary/reference-path discriminator must reach the actual kept caller, its full reference and both existing serialization attempts. A direct helper control alone does not prove caller propagation. The healthy partner must retain the genuine semantic oracle. Future OLD/GREEN varies only comparison policy over one frozen completed transport and the same fixed fixture/profile.

This normal escalation selects a complete prospective mechanism and finite validation material for a different genuine contract assessment. It grants neither Rust changes nor Native execution. Root adoption and explicit worker acknowledgment still precede implementation. Complete implementation, ordinary qualified regressions, HLD5 intent, full working/scoped, genuine LOCAL and final sprint gates remain due. End of amendment2 author phase.

### Adopted normative material: Q1758-Q1761-AMENDMENT3.md

# Q1758 and Q1761 amendment3

NORMAL prose remediation and scope escalation to Root INT and the continuing design owner. Preserve the original packet, amendment1, amendment2, all profiles and three contract reviews. This supplement supersedes amendment2's terminal treatment of the bookmark predicate/remap projection and extends its reference comparability family. Q1758 and Q1761 retain their IDs. Q1759's exact literal material remains prospectively resolved, with ordinary qualification pending. No source, progress, plan, helper or runtime change is authorized or claimed here.

## Finite selected closure

API-EDGES-AMENDMENT3 gives exact new signatures, fourteen edge refinements and every actual caller of the new bookmark and kept-proof carriers in the pinned images. All75 amendment2 edges and its exact existing reader/writer endpoints remain required. This supplement includes actual cross-crate work hidden behind the bookmark model methods and MainPartBlocks::current_source_model_matches. There is no selected omitted-callee discovery exception.

The selected operation is the ordinary to_bytes, staged-current-output, preparation, reopen/install and saved comparison continuation. Template=None and numeric parent=Some are independent operands. Its actual opening, cache, identifier, note/comment/glossary/header, debug and saved-comparison producers keep the same original account. Existing scoped-template and independent saves_as entry points are not called by this ordinary save path. Their real typed operations are not labeled metadata terminals or qualified by this packet. Their existing full F405 and scoped obligations remain.

The original lower text pin has actual writer/reparse lines22162/22171. Review prose uses nearby older offsets22160/22169. All operative indexes here use the actual authenticated Source10 image, not an unverified moving lower file.

## Bookmark projection transport

At Native document.rs30560/30561, selected Some calls the two new hidden public CT_P bool companions specified in API-EDGES. None calls existing ordinary methods. Native marked selection remains exactly left-to-right, including the conditional actual paragraph writer at30558. No predicate is replayed to discover a branch or collect accounting evidence. Lazy mutation still detaches only after the actual borrowed predicate returns true, and the remap result remains discarded as before.

The existing authored predicate, remap, refresh and projection become substantive private `_in` bodies with the optional actual parent. Their old facades select None. The predicate keeps raw marker and recursive Control short circuits before its real projection. The remap performs its existing raw marker edits and Control recursion before refresh. Neither a bool nor an Option is promoted to a new Result error route.

Control2421-2443 is a source-specific terminal: recursive raw marker byte edits and scalar marker-change predicates only. Keep its signatures and recursion unchanged. This is not a statement about other Control publishers. The paragraph refresh following that recursion is a real contextual producer and is included.

Projection retains its actual prefix-vector construction and one actual paragraph serialization. Some selects the already required contextual CT_P writer. The old serialization is_err catch still returns None. After the existing reader finds and consumes Start p, Some constructs WordParseContext with cursor=None and the actual capture, then calls the existing from_xml_with_revision_facts with the same prefix vector, root=None and all old fact/output operands None. That continues into from_xml_with_read_output. None calls the old from_xml_with_prefixes. Preserve its .ok().map(parsed.bookmark_markers), EOF/error catches and marker install behavior. Generated XML is never enrolled as fresh input, and optional cursor absence does not remove the Body parent.

A swallowed real Body refusal remains sticky. Do not add an earlier escaping error or force false where an old short circuit already returned true. The approved enclosing success boundary rejects an otherwise successful operation before external publication/install. An escaping old primary error retains priority.

The exact lower caller index separately identifies the eight unrelated legacy edit-to-refresh calls. They keep their current adapters in this selected-save increment. None of these edit entry points is reached by the selected bookmark canonicalization route. Their already required full F405 contextual migration is retained, including any available parent once that separate route is implemented. This supplement grants no general None exemption.

## All selected reference assertion families

ORACLE-EXITS-AMENDMENT3 names every additional reached fresh typed proof: opaque selector30803/30824, flush kept35783, retained-parse35793 and proved35808, and the actual public span writer34405. MainPartBlocks::current_source_model_matches12769 is also an explicit carrier into proved_document_matches12773. Its actual selected caller31739 supplies the same capture after the existing cached-context guard and before the unchanged validate_resource_limits predicate.

The exact kept helper adds capture and primary_clear and still returns unit. Its caller supplies actual status before/after primary selection. The helper always attempts the old fresh read when source is Some, now using the contextual CT_Document reader for Some capture. It snapshots actual status around that attempt and peeks only main_document.get(). It never warms or initializes that shared memo. With None, all old assertions run. With clear Some statuses, cached-versus-fresh equality and then fresh_matches run unchanged. A stored failed parse and a genuine changed model still fail their original clear semantic assertions.

For Some with a nonclear actual resource status, the real fresh read and cache peek still execute. No .ok() None is interpreted as semantic inequality or equal proof. Only the affected semantic assertions are withheld, and the helper returns unit. Inline proved and retained-source proof sites follow the same rule, retain their actual fresh read and .ok(), and continue their original primary bool. No new earlier Err is propagated from these formerly swallowed or void sites. No new error-string matching decides resource comparability.

The existing source span/block assertions at34394 compare primary bytes/ranges and stay unconditional. The public reference span writer still runs once at34405 in its old place. Its old if-let-Ok remains. Clear Some and None preserve child count and nonforeign-word child-byte assertions. A nonclear actual writer status withholds only those reference comparisons, while the original primary tuple follows its old path and the approved outer boundary retains refusal authority.

The metadata-only oracle inventory is explicit, not a class based on method names: modeled_owner_spans and its raw NsReader producer, relationship attribute scans, nested namespace owner/marker scans and unchanged OPC Arc identity checks. They construct no typed Word model and insert no namespace declaration. Keep their real scans, old assertions and catches unchanged. Suppressing existing diagnostic counts never suppresses Body work.

The existing assert_same_reopen and assert_same_canonicalization contracts remain unchanged, including both saved attempts, full canonicalization reference, actual two XML writer attempts and old short circuits. A genuine escaping primary old Err stays primary. Otherwise the actual Some or owned outer success gate refuses before returned/live installed success. No failed reference is skipped, reset, reseeded or treated as proof.

## Work, cases and impact

Each actual status read uses the approved check_refusal operation and its six existing observation units. Additional calls count actual attempts, branch and returned error String bytes/capacity. There is no guessed constant per oracle, second telemetry schema, new allowance or input credit. Real parser/writer/namespace work, including successful failed-prefix debits, remains observable independently of old diagnostic suppression.

CASES-AMENDMENT3 adds concrete C9-C12 experiments in existing Native document test carriers. They use the fixed C2/C6 and original bookmark inputs, actual selected opaque/flush callers, real source-qualified blocks, clear/None partners and original cache-panic checks. A direct helper-only result cannot close the selected-caller discriminator. No generated or forged proof record may replace actual source qualification. The existing1084 profile, B859, L106516 and284 remaining before selected prefix remain finite candidates. They do not predict all newly included reference multiplicities. A different first refusal, unavailable proof or fallback branch is setup/prefix classification, never claimed RED or a license to tune the budget.

All C1-C8 literals/profiles and both original and refined C2/C6 candidates remain byteexact and unqualified until ordinary execution on one frozen completed transport. Future OLD/GREEN uses the same transport and fixture, changing only comparison policy. No Native permission follows from this prose phase.

No new implementation source file/module is added beyond amendment2's existing building_block.rs disclosure. The new two public lower companions are in already selected text.rs and have actual Native callers30560/30561. Existing content_control.rs raw recursion remains unchanged. The existing HLD03/04/10/12/14 impact must record these APIs, legacy None dispositions, swallowed bool/Option behavior and shared numerical ownership before verification. Full feature, LOCAL, affected working/scoped and final-provider gates remain pending. This packet does not approve itself.

### Adopted callable and evidence contract: API-CALLERS-AMENDMENT1.json

```json
{
  "mode": "NORMAL prospective amendment, no source or execution permission",
  "ownership": "Owned only at actual outer independent validator seam. All selected nested Some calls borrow the same account. No derived-input acquisition.",
  "private_native": {
    "to_bytes_in": "(&mut self, parent: Option<&ParseCaptureWork<'_>>) -> Result<Vec<u8>>",
    "staged_current_output_in": "(&self, read_receipts: Option<&mut SavePartReadReceipts>, capture: &ParseCaptureWork<'_>) -> Result<(Self,bool)>",
    "prepare_staged_output_in": "(&mut self, read_receipts: Option<&mut SavePartReadReceipts>, capture: &ParseCaptureWork<'_>) -> Result<bool>",
    "assert_same_reopen": "(reopened: &Result<Document>, through_zip: &Result<Document>, capture: Option<&ParseCaptureWork<'_>>, statuses: [Result<()>;2]) -> Result<()>",
    "prepare_staged_package_in": "existing signature retained, Some(capture) from both contextual staging callers",
    "reopen_prepared_staged_with_limits_in": "existing signature retained, same Some parent through normalized save reopen",
    "reopen_staged_in": "existing signature retained, same parent through both read routes and actual opening writer-proof production"
  },
  "existing_native_signature_extensions": {
    "flush_to_package_in": "append capture: Option<&ParseCaptureWork<'_>> after current read_receipts",
    "flush_numbering_emission": "append capture: Option<&ParseCaptureWork<'_>> after current template",
    "flush_document_to_package_in": "append capture: Option<&ParseCaptureWork<'_>> after current template",
    "canonicalize_drawing_ids": "append capture: Option<&ParseCaptureWork<'_>> after current template",
    "canonicalize_all_drawing_ids": "append capture: Option<&ParseCaptureWork<'_>> after current template",
    "opaque_relationship_ids_from_serialized_story": "append capture: Option<&ParseCaptureWork<'_>> after current modeled_relationships",
    "opened_main_still_serializes": "append capture: Option<&ParseCaptureWork<'_>>",
    "serialized_main_part_matches": "append capture: Option<&ParseCaptureWork<'_>> after current expected",
    "serialized_main_part_in": "append capture: Option<&ParseCaptureWork<'_>> after current template",
    "serialized_main_part_with_scans": "append capture: Option<&ParseCaptureWork<'_>> after current template",
    "canonical_source_in": "append capture: Option<&ParseCaptureWork<'_>> after current template",
    "main_part_xml_in": "append capture: Option<&ParseCaptureWork<'_>> after current template",
    "MainPartBlocks::serialize_in": "append capture: Option<&ParseCaptureWork<'_>> after current template",
    "MainPartBlocks::assemble_in": "append capture: Option<&ParseCaptureWork<'_>> after current template",
    "MainPartBlocks::writer_bytes_match": "append capture: Option<&ParseCaptureWork<'_>> after current expected"
  },
  "public_lower_additions": {
    "ParseCaptureWork::check_refusal": "(&self) -> rdocx_oxml::Result<()>",
    "CT_Document::body_frame_xml_with_body_work": "(&self, capture: &ParseCaptureWork<'_>) -> Result<(Vec<u8>,Vec<u8>)>",
    "CT_Document::body_item_xml_with_body_work": "(&self, item: &BodyContent, capture: &ParseCaptureWork<'_>) -> Result<Vec<u8>>"
  },
  "existing_lower_core_extension": "write_body_item_in appends capture: Option<&ParseCaptureWork>. Same real body binding/context and actual child writer. Its scope-only Body start is not an emitted namespace invoice.",
  "existing_lower_public_retained": "body_frame_xml/body_item_xml/body_item_xml_with_ancestor_declarations retain ordinary signatures. Existing CT_Document::to_xml_with_body_work is used for full fallback.",
  "status_private_observation_fields": [
    "status_attempts",
    "status_clear",
    "status_refused",
    "status_unavailable",
    "status_error_bytes",
    "status_error_capacity_bytes"
  ],
  "status_census": "Add fields to HeldModelObservation and explicit BODY_HELD_OBSERVATION const initializer1564, derive Default/Copy remains. Actual check_refusal branches update after releasing state lock, lower C1 reset/read assertions use same existing Cell. Existing acquisition observe(0..10) meanings unchanged.",
  "ordinary_disposition": "Every nonselected actual caller supplies None or retains its existing independent facade. This is a documented current-scope boundary, not completed F405 entrypoint qualification."
}
```

### Adopted callable and evidence contract: FINITE-CASES-AMENDMENT1.json

```json
{
  "mode": "Finite ordinary design-validation experiments only, UNRUN. Complete transport and source-bound branch qualification remain prerequisites, not learned constants.",
  "package_setup": "OpcPackage::with_main_part(\"word/document.xml\", WORD_DOCUMENT), set exact main bytes, no related-story/glossary parts. Write/open actual ZIP bytes during setup with ordinary existing APIs. No typed/package edit or extra preparation after opening. This already valid package is the prepared input to the actual reopen core.",
  "setup_assertions": [
    "read_package().is_some()",
    "parsed.read_from_bytes true",
    "parsed.main_document initialized and equals current model",
    "main_body_scans.frame is None",
    "main_part_blocks is None",
    "main package bytes exactly the literal",
    "no notes/comments/glossary/story slots",
    "same parent from field_body_work(Staging), acquired before any test-generated output"
  ],
  "C2": {
    "literal": "<w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:body xmlns:q=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:x=\"urn:fx405:opaque\"><q:tbl><q:tr><q:tc><q:sdt><q:sdtContent><q:p><q:r><q:t>paid</q:t></q:r></q:p></q:sdtContent><x:opaque/></q:sdt></q:tc></q:tr></q:tbl></w:body></w:document>",
    "main_bytes": 344,
    "held_slots": [
      {
        "slot": "Body.root_attributes",
        "bytes": 120
      },
      {
        "slot": "SDT.extra_attributes namespace names and values",
        "bytes": 90
      },
      {
        "slot": "SDT.word_prefixes full encoded w/q/x and bare Word aliases",
        "bytes": 147
      },
      {
        "slot": "SDT.content_word_prefixes same concrete input bag",
        "bytes": 147
      },
      {
        "slot": "SDT RootSlot::Raw x:opaque",
        "bytes": 11
      },
      {
        "slot": "actual main OPC Arc, unique selected Staging slot",
        "bytes": 344
      }
    ],
    "B": 859,
    "L": 106516,
    "multiplier": 124,
    "reader_declaration_parts": [
      71,
      27
    ],
    "reader_D": 98,
    "first_typed_assertion": "Full CT_Document contextual parse must retain table/row/cell and one valid paragraph-owned SDT. The existing direct cursorNone control is not this assertion.",
    "Source13_unconditional_profile": {
      "repeat_full_main_reads": 1086,
      "residual": 88,
      "qualification": "Current Source13 reader-only transport. Its opening proof still uses independent ordinary writers. Candidate old panic if kept primary reaches Ok and reference reaches actual main98 refusal. Not evidence for the completed transport."
    },
    "complete_transport_profile": {
      "repeat_full_main_reads": 1085,
      "residual": 186,
      "expected_primary_frame": 98,
      "expected_after_primary": 88,
      "expected_reference_first_positive": "main SDT insertion98 refuses before its writer proof",
      "qualification": "Only if each repeated contextual main parse is reader-only98 and the completed primary opening proof executes exactly one frame98 with no other shared output. Full contextual parse factory itself is lower only and has no Native opening proof. These premises require ordinary test qualification."
    },
    "same_fixture_RED_rule": "Freeze one completed transport and fixed literals/counts, vary only unconditional comparison versus proposed status policy. Do not mix Source13 1086 with completed-transport1085 and call it same-fixture RED/GREEN.",
    "remaining_unknowns": [
      "full CT_Document cursorSome observation agrees with predicted98 and typed owner",
      "model-held slots exactly listed with no hidden raw/context slot",
      "all reached primary read/proof/install branches pay exactly the stated prefix under the complete new transport",
      "same parent transport in any secondary debug writer oracle"
    ]
  },
  "C6": {
    "literal": "<w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:body xmlns:q=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:x=\"urn:fx405:opaque\"></w:body></w:document>",
    "main_bytes": 211,
    "held_slots": [
      {
        "slot": "Body.root_attributes same120-byte q/x record",
        "bytes": 120
      },
      {
        "slot": "actual unique main OPC Arc",
        "bytes": 211
      }
    ],
    "B": 331,
    "L": 41044,
    "multiplier": 124,
    "pre_spend": "416 actual body_frame_xml_with_body_work calls on this same held document, each successful q71 thenx27, checking returned frame and tail. No direct debit or numeric allowance mutation.",
    "pre_spend_bytes": 40768,
    "residual_before_reads": 276,
    "expected_reads": "Primary kept model and reference fresh empty Body parse have zero reader insertion. Each actual Native opening proof executes one frame98, leaving80 after both successful reads.",
    "saved_first_positive": "Saved clone is cold because clone_for_debug_reference30471 clears parsed/main_part_blocks/main_body_scans. canonicalize_drawing_ids -> canonicalize_all_drawing_ids31697 canonical_source -> serialized_main_part -> MainPartBlocks::serialize_in(empty content) -> assemble_in13199 -> actual frame writer. q declaration71 succeeds, leaving9, thenx declaration27 refuses. This is two actual writer reservations, not a presumed reader98 reservation.",
    "expected_saved_order": "First saved clone/save and second saved clone/save both execute in old order on the same parent. The first ordinary Body error is not compared as an old semantic mismatch. Later sticky prefix is retained. Primary read Ok cannot be accepted.",
    "remaining_unknowns": [
      "no other positive namespace producer before cold save first frame under the fully rebound context",
      "opening proof and post-open install exact frame multiplicity",
      "all relevant debug comparison writer attempts classified without resource panic",
      "no changed slot/grammar/default section state introduced by setup"
    ]
  },
  "C3_healthy": "Same sealed literals, fresh genuinely acquired full owner and zero pre-spend. Both reads and both saves must complete with old model/identifier/package/byte oracle active. Original kept and cold paths must actually be reached.",
  "C4_priority": "Keep three independent None tests and original errors. Add primary old Err plus later actual refusal, retaining exact primary error without status finalization override.",
  "C5_oracle": "Two genuinely different successful documents plus clear real parent must still fail old model equality. Not a normal-produced mismatch claim.",
  "qualification_protocol": [
    "Author inside existing Native document test module only, no new binary/file or probe ENV.",
    "First assert all source-derived setup/typed/cached preconditions. An earlier failure is SETUP/UNQUALIFIED, not semantic RED.",
    "Pin one complete-transport source variant with old unconditional comparison and run ordinary exact test under Root separate compiler grant. Only intended late old panic qualifies RED.",
    "Apply only adopted status/refusal remedy to that same source/fixture, then require ordinary actual refusal without panic and healthy counterpart.",
    "Never change literal/count/budget to match observed failure. A contradicted premise returns to source reconciliation and a distinct reviewed fixture epoch."
  ]
}
```

### Adopted callable and evidence contract: TRANSITIVE-AMENDMENT2.json

```json
{
  "mode": "NORMAL prospective AMENDMENT2, no source/runtime approval",
  "precedence": "Supersedes amendment1 discovery caveat for this selected continuation. This is the finite complete transitive carrier/endpoint contract, including conditional cache and related-story branches. No unknown selected None seam is approved.",
  "parent_type": "Option<&rdocx_oxml::document::ParseCaptureWork<'_>>",
  "signature_rule": "Every named existing carrier below appends this final parameter, retaining every original argument, generic/lifetime parameter and return type. Existing *_in receivers remain substantive. Public ordinary signatures retain facades, selecting None. Every edge below in the selected continuation passes its actual Some parent. An omitted existing public facade cannot be used as an internal transport path.",
  "Document_and_free_carriers": {
    "main_selection_and_canonicalization": [
      "unchanged_main_part",
      "unchanged_main_part_checks",
      "opened_main_still_serializes",
      "serialized_main_part_matches",
      "canonicalize_typed_identifiers",
      "canonicalize_bookmark_ids",
      "canonicalize_toc_bookmark_ids",
      "canonicalize_drawing_ids",
      "canonicalize_beside_unchanged_main_part",
      "canonicalize_all_drawing_ids",
      "opaque_relationship_ids_from_serialized_story",
      "main_story_relationship_ids",
      "canonicalize_image_parts",
      "remap_authored_nested_story_relationships",
      "canonical_retained_main_part"
    ],
    "current_writer_and_reopen_install": [
      "serialized_main_part_in",
      "serialized_main_part_with_scans",
      "canonical_source_in",
      "canonical_source_from",
      "main_part_xml_in",
      "main_part_parses_to_model",
      "install_carried_body_scans",
      "install_carried_blocks",
      "main_part_with_body_spans"
    ],
    "cache_parse_and_writer_helpers": [
      "source_blocks",
      "producer_source_blocks",
      "source_blocks_in",
      "package_main_part_blocks",
      "scoped_normalization_context",
      "scoped_children_correspond",
      "read_scoped_normalization_child",
      "normalize_scoped_parsed_child",
      "normalized_scoped_child",
      "prove_empty_body_frame",
      "parse_one_child"
    ],
    "part_preparation": [
      "ensure_referenced_hyperlink_style",
      "load_header_footer",
      "flush_dirty_related_story_models_in",
      "refresh_related_story_caches_in",
      "flush_to_package_in",
      "flush_numbering_emission",
      "flush_document_to_package_in",
      "serialized_note_fragment",
      "serialized_footnote_fragment",
      "close_typed_story_drawing_namespaces",
      "close_content_fragment_namespaces",
      "replay_nested_namespace_declarations_in"
    ]
  },
  "MainPartBlocks_carriers": [
    "edited",
    "qualify_document_children",
    "proved_document",
    "proved_document_matches",
    "canonical_retained",
    "writer_bytes_match",
    "serialize_in",
    "assemble_in"
  ],
  "BodyBlockScan_carriers": [
    "read_source_child",
    "read_child"
  ],
  "Parsed_main_document": "append optional parent and use contextual from_xml only in actually executed existing lazy initialization. All selected method-reference adapters become closures retaining the same parent.",
  "building_block_load_glossary": "Existing pub(crate) fn load_glossary(package:&OpcPackage,document_part:&str,parent:Option<&ParseCaptureWork>) -> Result<Option<(String,CT_GlossaryDocument)>>. Adds existing Native building_block.rs explicitly to F405 implementation scope, no new file or module. Ordinary nonselected calls pass None.",
  "lower_already_approved_but_not_all_implemented": {
    "CT_Comments::to_xml_with_body_work": "(&self, work:&ParseCaptureWork) -> Result<Vec<u8>>",
    "CT_GlossaryDocument::to_xml_with_body_work": "(&self, work:&ParseCaptureWork) -> Result<Vec<u8>>",
    "CT_Footnotes::to_xml_footnotes_with_body_work": "(&self, work:&ParseCaptureWork) -> Result<Vec<u8>>",
    "CT_Footnotes::to_xml_endnotes_with_body_work": "(&self, work:&ParseCaptureWork) -> Result<Vec<u8>>",
    "CT_P::to_xml_with_body_work": "<W:Write>(&self, writer:&mut Writer<W>, work:&ParseCaptureWork) -> Result<()>",
    "reader_endpoints": "Existing approved CT_Document,CT_P,CT_Footnotes,CT_Comments,CT_HdrFtr,CT_GlossaryDocument contextual reader signatures unchanged. Source9 read companions exist, most part writer companions remain prospective in these pinned images."
  },
  "additional_explicit_public_lower_companions": {
    "CT_Document::to_xml_with_body_spans_with_body_work": "(&self, work:&ParseCaptureWork) -> Result<(Vec<u8>,Range<usize>,Vec<Range<usize>>)>; same actual write_part marks and post-write shifts",
    "CT_Inline::to_xml_with_body_work": "<W:Write>(&self, writer:&mut Writer<W>, work:&ParseCaptureWork) -> Result<()>; same existing to_xml_in with added optional parent",
    "CT_Anchor::to_xml_with_body_work": "<W:Write>(&self, writer:&mut Writer<W>, work:&ParseCaptureWork) -> Result<()>; same existing to_xml_in with added optional parent and reached nested Body writers",
    "close_content_fragment_namespaces_with_body_work": "(xml:&[u8],scope:&BTreeMap<String,String>,work:&ParseCaptureWork) -> Result<Vec<u8>>; share actual FragmentNamespaceClosure read/write, charge actual new namespace output after old read results before allocation"
  },
  "amendment1_public_lower_retained": "check_refusal, body_frame_xml_with_body_work, body_item_xml_with_body_work remain exactly amendment1 signatures. None of these new companions is claimed already named or implemented by the old general mandate.",
  "replay_namespace_output": "Append parent to existing replay_nested_namespace_declarations_in. Charge actual missing namespace declaration bytes in its existing missing-attribute producer before output, after old selection/errors. Namespace replay copies/removals do not acquire, reset or invoice a guessed output length. Template output quota and Body namespace bill retain their distinct existing units.",
  "scoped_template_boundary": "Existing actual Scoped operation producers and Source13 Field normalization/preflight are already selected explicit Some boundaries. Template=None never implies numeric parent=None. No Source permission or template output allowance is granted by numeric transport.",
  "terminal_no_Body_context": [
    "OPC metadata lookup, relationship allocation and raw ZIP write",
    "raw namespace/identifier/relationship scan helpers that do not construct a typed Word owner or insert namespace output",
    "numbering/styles/settings/web-settings/theme/font/core/custom-properties scalar/property serializers and parsers, preserving the approved non-Body styles adapter None dispositions",
    "related_story_parts/active_header_footer_parts/header_footer_rel_ids/header_footer_part_name: source-verified metadata selectors, no typed load",
    "append_generated_note_fragments_to_root/generated_note_namespace_edits: existing selected-copy/removal and closing-tag operations, no added namespace declarations",
    "cached_document_read_context/reconcile_readback and raw identifier/namespace proof helpers: reuse/read facts only, no new typed reader/writer invocation"
  ],
  "terminal_rules": "Terminal selection is source-specific, never based on a name alone. Existing calls that actually construct typed Word models or emit missing declarations are listed above, not hidden in terminal classes. No output XML or lazily captured model is used to acquire B.",
  "lazy_cache_rule": "Borrow parent only while the existing get_or_init or actual cache-miss operation executes. Store only old result/facts, never a borrowed parent or work owner in a retained cache. A hit performs no invented parser or invoice. A swallowed Body failure is sticky and cannot become accepted success at an enclosing boundary.",
  "edges": [
    [
      "to_bytes_in",
      "validate_model_resource_limits_in",
      "old first validator, None acquires once, Some borrows"
    ],
    [
      "to_bytes_in",
      "staged_current_output_in",
      "same selected capture, no second validator"
    ],
    [
      "staged_current_output_in",
      "prepare_staged_output_in",
      "same capture before comment catch"
    ],
    [
      "prepare_staged_output_in",
      "CT_Comments::from_xml_with_body_work",
      "same old optional part and .ok() catch"
    ],
    [
      "prepare_staged_output_in",
      "prepare_staged_package_in",
      "templateNone plus Somecapture is contextual"
    ],
    [
      "prepare_staged_package_in",
      "prepare_current_field_models",
      "existing Source13 Some preflight/normalization boundary"
    ],
    [
      "prepare_staged_package_in",
      "ensure_referenced_hyperlink_style",
      "append parent, preserve early Hyperlink style hit"
    ],
    [
      "ensure_referenced_hyperlink_style",
      "load_header_footer",
      "actual old root filter then contextual CTHdrFtr .ok()"
    ],
    [
      "ensure_referenced_hyperlink_style",
      "CT_Footnotes::from_xml_with_body_work",
      "same optional endnote source, retain old Ok-pattern catch"
    ],
    [
      "prepare_staged_package_in",
      "canonicalize_typed_identifiers",
      "same parent"
    ],
    [
      "canonicalize_typed_identifiers",
      "canonicalize_bookmark_ids",
      "same parent"
    ],
    [
      "canonicalize_bookmark_ids",
      "canonicalize_toc_bookmark_ids",
      "same parent after old authored-ID work"
    ],
    [
      "canonicalize_bookmark_ids / canonicalize_toc_bookmark_ids",
      "CT_Document writer and reader / CT_P writer",
      "same old remap/refresh branches, contextual lower endpoints, old catches preserved"
    ],
    [
      "prepare_staged_package_in",
      "flush_dirty_related_story_models_in",
      "call directly with (templateNone,Someparent), not ordinary facade"
    ],
    [
      "prepare_staged_package_in",
      "canonicalize_drawing_ids",
      "same parent"
    ],
    [
      "canonicalize_drawing_ids",
      "unchanged_main_part",
      "same parent through selector itself"
    ],
    [
      "unchanged_main_part",
      "opened_main_still_serializes",
      "same parent before any cached checks"
    ],
    [
      "unchanged_main_part",
      "unchanged_main_part_checks",
      "same borrowed operand captured only during existing lazy initialization"
    ],
    [
      "unchanged_main_part",
      "serialized_main_part_matches",
      "same parent after cached checks"
    ],
    [
      "unchanged_main_part_checks",
      "opaque_relationship_ids_from_serialized_story / canonical_source_in",
      "both actual old calls, neither through None facade"
    ],
    [
      "opened_main_still_serializes",
      "Parsed::main_document / serialized_main_part_matches",
      "lazy typed read if actually reached receives same parent"
    ],
    [
      "canonicalize_drawing_ids",
      "canonicalize_beside_unchanged_main_part / canonicalize_all_drawing_ids",
      "primary kept or cold old choice, same parent"
    ],
    [
      "canonicalize_drawing_ids",
      "canonicalize_all_drawing_ids full reference",
      "always same parent even with templateNone, old proof-off/suppression extents"
    ],
    [
      "canonicalize_drawing_ids",
      "assert_same_canonicalization",
      "refusal-aware helper with actual two status snapshots"
    ],
    [
      "canonicalize_beside_unchanged_main_part",
      "canonicalize_related_story_relationships / canonicalize_image_parts",
      "raw related relationship rewrite is no typed parser, image helper carries parent to conditional canonical_source"
    ],
    [
      "canonicalize_all_drawing_ids",
      "opaque_relationship_ids_from_serialized_story / main_story_relationship_ids",
      "same parent through both selection helpers"
    ],
    [
      "canonicalize_all_drawing_ids",
      "canonical_source_in / canonicalize_image_parts",
      "same parent for direct and delegated writer calls"
    ],
    [
      "canonicalize_all_drawing_ids",
      "remap_authored_nested_story_relationships / canonical_retained_main_part",
      "same parent through real parse/remap fallback"
    ],
    [
      "canonicalize_all_drawing_ids",
      "package_main_part_blocks / source_blocks_in / MainPartBlocks::canonical_retained",
      "all cache fallback readers inherit"
    ],
    [
      "opaque_relationship_ids_from_serialized_story",
      "opened_main_still_serializes / Parsed::main_document / CT_Document reader / canonical_source_in / CT_Document writer",
      "every actual old fallback and debug read, .ok() shape unchanged"
    ],
    [
      "main_story_relationship_ids / canonicalize_image_parts / remap_authored_nested_story_relationships",
      "canonical_source_in",
      "direct parent, preserve old .ok()/fallback and image eligibility"
    ],
    [
      "remap_authored_nested_story_relationships / canonical_retained_main_part",
      "CT_Document::from_xml_with_body_work",
      "same produced XML, no generated-input acquisition"
    ],
    [
      "prepare_staged_package_in",
      "refresh_related_story_caches_in",
      "direct (templateNone,Someparent), not ordinary facade"
    ],
    [
      "prepare_staged_package_in",
      "flush_to_package_in",
      "same parent into numbering and dirty/glossary branches"
    ],
    [
      "flush_to_package_in",
      "flush_numbering_emission / flush_dirty_related_story_models_in",
      "same parent, original call and restore order"
    ],
    [
      "flush_numbering_emission",
      "flush_document_to_package_in",
      "same parent while preserving numbering restore on Err"
    ],
    [
      "flush_document_to_package_in",
      "opened_main_still_serializes / Parsed::main_document / CT_Document reader / main_part_xml_in",
      "every actual fast/cold/error path keeps parent"
    ],
    [
      "flush_document_to_package_in",
      "replay_nested_namespace_declarations_in",
      "same parent at actual declaration insertion, not generic byte copies"
    ],
    [
      "main_part_xml_in",
      "canonical_source_in",
      "same parent"
    ],
    [
      "canonical_source_in / canonical_source_from",
      "serialized_main_part_in / MainPartBlocks::serialize_in",
      "same parent through source-record copy and temporary alternate frame"
    ],
    [
      "serialized_main_part_matches / serialized_main_part_in",
      "MainPartBlocks::writer_bytes_match / serialized_main_part_with_scans",
      "same parent even before cache eligibility"
    ],
    [
      "serialized_main_part_with_scans",
      "MainPartBlocks::writer_bytes_match / MainPartBlocks::serialize_in",
      "same parent on cache test, assembly and fallback"
    ],
    [
      "MainPartBlocks::serialize_in",
      "CT_Document::body_item_xml_with_body_work / MainPartBlocks::assemble_in / recursive serialize_in / CT_Document::to_xml_with_body_work",
      "all real writers, old recursive fallback order"
    ],
    [
      "MainPartBlocks::assemble_in",
      "CT_Document::body_frame_xml_with_body_work / prove_empty_body_frame",
      "frame emission then actual empty-frame certificate, separate reached work"
    ],
    [
      "MainPartBlocks::writer_bytes_match",
      "CT_Document::body_frame_xml_with_body_work",
      "old frame writer executes before eligibility test"
    ],
    [
      "prove_empty_body_frame",
      "CT_Document::from_xml_with_body_work / CT_Document::to_xml_with_body_work",
      "preserve parser then writer .ok() and exact comparison"
    ],
    [
      "package_main_part_blocks",
      "source_blocks",
      "same parent"
    ],
    [
      "source_blocks",
      "canonical_source_in / source_blocks_in / producer_source_blocks / CT_Document read+write",
      "all existing branches, no new probe"
    ],
    [
      "producer_source_blocks",
      "MainPartBlocks::proved_document_matches / BodyBlockScan::read_source_child / scoped_normalization_context / MainPartBlocks::writer_bytes_match / scoped_children_correspond",
      "same parent through normalization and child certificates"
    ],
    [
      "source_blocks_in",
      "MainPartBlocks::proved_document / BodyBlockScan::read_source_child",
      "same parent through replaced child reads"
    ],
    [
      "MainPartBlocks::edited / MainPartBlocks::qualify_document_children / MainPartBlocks::canonical_retained",
      "CT_Document reader / BodyBlockScan::read_source_child / MainPartBlocks::proved_document",
      "same parent through actual tail parse, qualification and retained remap"
    ],
    [
      "MainPartBlocks::proved_document / MainPartBlocks::proved_document_matches",
      "BodyBlockScan::read_child",
      "actual cache miss/cross-context reader inherits"
    ],
    [
      "BodyBlockScan::read_child",
      "parse_one_child",
      "same parent in direct and lazy/cross-scope fallback"
    ],
    [
      "BodyBlockScan::read_source_child / parse_one_child",
      "CT_Document read / item write / shell read+write",
      "all actual original readers/writers, keep old fallible sequence"
    ],
    [
      "scoped_children_correspond",
      "scoped_normalization_context / normalized_scoped_child / normalize_scoped_parsed_child",
      "same parent through existing normalization alternatives"
    ],
    [
      "scoped_normalization_context / normalized_scoped_child / normalize_scoped_parsed_child / read_scoped_normalization_child",
      "contextual CT_Document frame/item/full writer and CT_Document reader",
      "all actual old calls in helper body inherit"
    ],
    [
      "reopen_staged_in",
      "from_package_reusing / from_bytes_with_limits_in",
      "same parent in primary and actual ZIP reference"
    ],
    [
      "from_package_reusing",
      "Parsed::main_document / MainPartBlocks::proved_document / MainPartBlocks::serialize_in",
      "all actual main selection and later opening proof"
    ],
    [
      "from_package_reusing",
      "CT_Document / CT_Footnotes / CT_Comments contextual readers",
      "old reader/catch order unchanged"
    ],
    [
      "from_package_reusing",
      "building_block::load_glossary",
      "optional parent forwarded into exact existing validated part selector"
    ],
    [
      "building_block::load_glossary",
      "CT_GlossaryDocument::from_xml_with_body_work",
      "same actual resolved XML after all old relationship/content checks"
    ],
    [
      "reopen_staged_in",
      "install_carried_body_scans / install_carried_blocks",
      "same parent for all actually called proof/readback writers"
    ],
    [
      "install_carried_body_scans",
      "main_part_with_body_spans",
      "same parent only after actual existing carried.frame test"
    ],
    [
      "install_carried_blocks",
      "opened_main_still_serializes / CT_Document writer / MainPartBlocks::proved_document",
      "same parent in existing success and fallback branches"
    ],
    [
      "main_part_with_body_spans",
      "serialized_main_part_in / CT_Document::to_xml_with_body_spans_with_body_work",
      "same parent including existing debug public-writer counterpart"
    ],
    [
      "flush_dirty_related_story_models_in",
      "CT_Footnotes contextual reader / serialized_footnote_fragment / close_typed_story_drawing_namespaces / CT_Footnotes contextual writer",
      "old existing/additive/new-part branches and order unchanged"
    ],
    [
      "flush_dirty_related_story_models_in",
      "CT_Comments::to_xml_with_body_work / close_typed_story_drawing_namespaces",
      "same actual clone and stored bytes, no new serializer"
    ],
    [
      "flush_to_package_in",
      "CT_GlossaryDocument::to_xml_with_body_work",
      "same dirty-only writer"
    ],
    [
      "refresh_related_story_caches_in",
      "CT_Footnotes::from_xml_with_body_work / CT_Comments::from_xml_with_body_work",
      "same actual parts and template fallback, dirty reset after old success"
    ],
    [
      "serialized_footnote_fragment",
      "serialized_note_fragment",
      "same parent"
    ],
    [
      "serialized_note_fragment",
      "CT_Footnotes footnote/endnote contextual writer / close_content_fragment_namespaces",
      "same one-note clone, owner scan and closure order"
    ],
    [
      "close_typed_story_drawing_namespaces",
      "CT_Inline / CT_Anchor contextual writer / close_content_fragment_namespaces",
      "same old authored-only branch and replacement order"
    ],
    [
      "close_content_fragment_namespaces",
      "lower close_content_fragment_namespaces_with_body_work",
      "same existing read/write producer, no duplicate closure"
    ],
    [
      "assert_same_reopen",
      "to_bytes_in(Someparent) twice",
      "both real saved clones/calls retain order, clear semantic assertions retained"
    ],
    [
      "assert_same_canonicalization",
      "CT_Document::to_xml_with_body_work twice",
      "both real lower writers, same parent, clear old .ok() comparison retained"
    ]
  ],
  "old_occurrence_index": "AMENDMENT1 API-CALLERS covers earlier fifteen endpoints and old1127 rows, unchanged. This supplementary index covers newly selected helpers only.",
  "ordinary_and_owned_exits": "Selected Some edges neither acquire nor finish. The independent outer to_bytes facade acquires after old typed checks and finishes once after successful ZIP, before live installation. Existing other independent entry facades retain their explicit None at the old public boundary, with full F405 nonselected caller debt unchanged. An inherited chain may not bounce through them.",
  "error_exits": "All old ?/.ok()/unwrap_or_default/fallback order retained. No later status replaces an escaping primary old Err. A success after a swallowed resource failure cannot escape actual same-parent success check. No reset/refund/new generated root.",
  "work": "All existing old work callbacks remain, each reached reader/writer/namespace addition actual. Root overrides suppress only their existing diagnostic families. The six private status fields from amendment1 count actual calls/branches/error String storage with complete initializer/default/reset/read coverage; secondary oracle adds calls to that same mechanism, no second telemetry schema."
}
```

### Adopted callable and evidence contract: SECONDARY-ORACLE-AMENDMENT2.json

```json
{
  "scope": "Q1761 secondary canonicalization oracle, same refusal-comparability rule, no source edit",
  "caller": "canonicalize_drawing_ids31066 passes same optional numeric parent into selector, kept primary31080 and whole reference31084. Template None for reference remains None while parent remains Some. Keep CanonicalBlockProofOff and without_staging_work exactly around the old full reference.",
  "helper_signature": "fn assert_same_canonicalization(document:&Document,result:&Result<()>,full:&Document,full_result:&Result<()>,parent:Option<&ParseCaptureWork>,statuses:[Result<()>;2]) -> Result<()>",
  "stage_order": [
    "Execute primary canonicalization, retain its Result, snapshot actual status",
    "Always execute full canonicalization reference, retain its Result, snapshot actual status",
    "If None, execute exactly old Result/model/.ok() XML/package/identifier assertions with ordinary writers, and no status reads",
    "If Some and both stage statuses clear, preserve old Result variant/error-string check before model comparison. A genuine disagreement still panics",
    "If comparable, retain old model equality first. A known model mismatch still panics before both XML writers, matching old short-circuit behavior",
    "If both models are available and prior state is resource-incomparable, do not declare them equal; continue the two real serialization attempts below without an equivalence panic",
    "Snapshot, run document.document.to_xml_with_body_work(parent), snapshot, then snapshot/run full.document.to_xml_with_body_work(parent)/snapshot, retaining the exact existing writer order",
    "Only while all relevant stage statuses are clear compare the same old .ok() XML results, then package and identifier equality in the old order",
    "If a status is nonclear and primary result is Err, helper returns Ok so caller returns that exact owned primary Err",
    "If a status is nonclear and primary result is Ok, helper returns the earliest actual nonclear status error before accepting the primary mutation",
    "No finish, reset, refund, independent acquisition or new output-derived account. Do not skip either full reference or reached XML writer because status became nonclear"
  ],
  "old_error_note": "The two original XML .ok() catches remain .ok() for semantic comparison. Only actual status, not XML error text, decides comparability. No new comparison of serialization error strings is introduced.",
  "carriers": [
    "unchanged_main_staging_preserves_save_bytes_and_error_order119833",
    "unchanged_main_staging_reuse_counts_actual_work117200",
    "in_memory_reopen_keeps_related_part_errors_and_drops_stale_main_checks116715",
    "saves_as_checks_changed_related_parts_with_unchanged_main120021"
  ],
  "case_C7": "In existing unchanged-main carrier, use exact C6 empty Body literal and fresh actual held owner. Obtain real nonclear state through the actual contextual frame producer, no debit setter. Invoke secondary helper with actual canonicalization Results and same model views, assert both contextual serialization attempts and ordinary primary-Ok refusal without panic. Distinct caller integration partner must actually reach kept canonicalize_drawing_ids plus whole reference before credit.",
  "case_C8": "Healthy C6 parent with zero pre-spend preserves old model/XML/package/identifier oracle. The direct genuine different-model discriminator still panics with clear status before XML as old code. None retains original oracle and no new status calls.",
  "related_case": "Retain existing related-part fixtures and their original first errors, add Some-parent through real dirty-note/comment refresh and glossary/header optional reads at their actual endpoints. These cases exercise conditional generic-save edges omitted by main-only C2/C6. No threshold or literal is learned from failure.",
  "execution": "Prospective and unrun. Ordinary bounded authoring/execution needs separate Root grant."
}
```

### Adopted callable and evidence contract: PROFILE-AMENDMENT2.json

```json
{
  "prior_profiles": "All C1-C6 literals, profiles and old files remain immutable, prospective and unqualified until ordinary execution. These are distinct source-derived amendment2 refinements, never old runtime evidence.",
  "new_known_producer": "MainPartBlocks::assemble_in13270 calls prove_empty_body_frame14312. That helper performs a real CT_Document read followed by real to_xml14321. Both retain the parent, separate from initial frame emission13199. A kept main selection does not erase these calls.",
  "C2_refinement": {
    "same_literal_bytes": 344,
    "same_B": 859,
    "same_L": 106516,
    "candidate_lower_reader_repeats": 1084,
    "remaining_before_native": 284,
    "known_two_frame_outputs": 196,
    "remaining_after_known_primary_outputs": 88,
    "next_ZIP_reader_SDT_demand": 98,
    "qualification": "Additional selected child/cache/debug producers must be included by exact source-bound ordinary assertions. This refinement is not a claim that two frame outputs exhaust the complete primary prefix. No runtime or semantic RED claimed."
  },
  "C6_refinement": {
    "same_literal_bytes": 211,
    "same_B": 331,
    "same_L": 41044,
    "candidate_actual_frame_repeats": 414,
    "repeated_output_bytes": 40572,
    "remaining_before_native": 472,
    "candidate_primary_opening_outputs": 196,
    "candidate_ZIP_opening_outputs": 196,
    "remaining_after_two_reads": 80,
    "first_cold_save_path": "canonicalize_all_drawing_ids31376 -> main_story_relationship_ids32043 -> canonical_source_in -> serialized_main_part -> empty MainPartBlocks::serialize_in -> assemble_in frame. This precedes the later direct canonical_source31697. Old .ok() selector catch remains sticky before a later escaping failure.",
    "ordered_first_reservations": [
      71,
      27
    ],
    "after_successful_q": 9,
    "qualification": "Ordinary test must establish no extra positive output before/after these stages. Exact branch/carry/secondary-oracle visits are asserted, not presumed. Same completed transport and same selected refinement fixture for future OLD/GREEN, vary only comparison policy."
  },
  "unchanged_qualification_protocol": "Existing finite-case first assertions and setup failure classification remain. Literal/B/debit/multiplicity contradictions return to source reconciliation in a new immutable epoch. No quota setter, learned amount, hidden parser, private controller, probe environment or source reseed."
}
```

### Adopted callable and evidence contract: API-EDGES-AMENDMENT3.json

```json
{
  "mode": "Prospective normal prose amendment3, no source or execution approval",
  "scope": "The existing ordinary to_bytes/staged-current-output/preparation/reopen/install/save-comparison continuation and its reached cache/identifier/related-story branches. Adds the following exact transitive edges to amendment2, not a replacement save mechanism.",
  "public_additions": {
    "CT_P::authored_bookmark_remap_changes_with_body_work": "(&self,remap:&HashMap<i32,i32>,capture:&ParseCaptureWork) -> bool",
    "CT_P::remap_authored_bookmark_ids_with_body_work": "(&mut self,remap:&HashMap<i32,i32>,capture:&ParseCaptureWork) -> bool"
  },
  "private_lower_substantive": {
    "authored_bookmark_remap_changes_in": "(&self,remap:&HashMap<i32,i32>,capture:Option<&ParseCaptureWork>) -> bool",
    "remap_authored_bookmark_ids_in": "(&mut self,remap:&HashMap<i32,i32>,capture:Option<&ParseCaptureWork>) -> bool",
    "refresh_bookmark_projection_in": "(&mut self,capture:Option<&ParseCaptureWork>) -> bool",
    "bookmark_projection_in": "(&self,capture:Option<&ParseCaptureWork>) -> Option<Vec<BookmarkMarker>>"
  },
  "old_lower_facades": "Existing bool methods and refresh_bookmark_projection/bookmark_projection remain ordinary None adapters sharing these substantive bodies. No extra execution of a predicate or projection. The two public contextual additions select Some, do not acquire or finalize, and retain old bool/Option catches.",
  "native_carrier_delta": {
    "MainPartBlocks::current_source_model_matches": "(&self,xml:&[u8],current:&CT_Document,capture:Option<&ParseCaptureWork>) -> bool; cached context check then proved_document_matches with same capture then old validate_resource_limits().is_ok() exactly",
    "assert_kept_main_document_without_initializing": "(kept:Option<&Parsed>,source:Option<&[u8]>,current:&CT_Document,capture:Option<&ParseCaptureWork>,primary_clear:bool) -> (); fresh contextual read is always attempted for existing Some(source), cache access remains .get() only, no early Result propagation"
  },
  "edges": [
    [
      "Native canonicalize_bookmark_ids30560",
      "CT_P::authored_bookmark_remap_changes_with_body_work",
      "Some only, same borrowed paragraph, old marked short circuit"
    ],
    [
      "Native canonicalize_bookmark_ids30561",
      "CT_P::remap_authored_bookmark_ids_with_body_work",
      "Some only after predicate true, same lazy mutable-detach seam, returned bool still discarded"
    ],
    [
      "authored_bookmark_remap_changes_in",
      "bookmark_marker_remap_changes / Control::authored_bookmark_remap_changes / bookmark_projection_in",
      "left-to-right old any/|| short circuit, no speculative projection"
    ],
    [
      "remap_authored_bookmark_ids_in",
      "remap_authored_bookmark_marker / Control::remap_authored_bookmark_ids / refresh_bookmark_projection_in",
      "same raw edits and recursion before actual projection"
    ],
    [
      "refresh_bookmark_projection_in",
      "bookmark_projection_in",
      "Some installs only parsed marker vector, None remains false"
    ],
    [
      "bookmark_projection_in22162",
      "CT_P::to_xml_with_body_work",
      "same Vec writer once for Some, old to_xml for None; is_err returns old None"
    ],
    [
      "bookmark_projection_in22171",
      "CT_P::from_xml_with_revision_facts -> from_xml_with_read_output",
      "same consumed Start p, retained prefix vector and root=None; Some builds WordParseContext {cursor:None,capture}, all source/output fact arguments remain None; retain .ok().map(bookmark_markers). None calls old from_xml_with_prefixes"
    ],
    [
      "canonicalize_all_drawing_ids31739",
      "MainPartBlocks::current_source_model_matches",
      "same optional capture through actual selected record predicate"
    ],
    [
      "MainPartBlocks::current_source_model_matches12773",
      "MainPartBlocks::proved_document_matches",
      "same capture, not terminal metadata"
    ],
    [
      "opaque_relationship_ids_from_serialized_story30803",
      "CT_Document::from_xml_with_body_work",
      "actual debug fresh read, same source, retain .ok()"
    ],
    [
      "opaque_relationship_ids_from_serialized_story30824",
      "assert_kept_main_document_without_initializing",
      "same parent and real primary status, within old suppression extent"
    ],
    [
      "flush_document_to_package_in35783",
      "assert_kept_main_document_without_initializing",
      "same parent and real primary status, within old suppression extent"
    ],
    [
      "flush_document_to_package_in35793 / 35808",
      "CT_Document::from_xml_with_body_work",
      "same actual fresh reads, old .ok() and assertions subject to oracle policy"
    ],
    [
      "main_part_with_body_spans34405",
      "CT_Document::to_xml_with_body_spans_with_body_work",
      "same contextual actual debug writer and if-let-Ok condition, exact byte/span assertions when comparable"
    ]
  ],
  "Control_terminal_proof": "Pinned Control2421-2443 recurses only over RawXml marker byte edits and nested Control, with scalar bookmark predicates. No typed parser, writer or namespace declaration producer occurs there. Keep both Control signatures/recursion unchanged. Their raw remap effects still precede the paragraph contextual refresh.",
  "selected_native_none": "When capture=None preserve ordinary public lower facades and exact old assertions. Template=None never selects numeric None if capture=Some.",
  "other_caller_disposition": "Native30560/30561 and31739 are selected Some. Native106391 and current_source_model_matches86059/86060 are ordinary test calls and retain explicit None or ordinary public facades. Existing direct helper tests89232/89240/89253/89257 pass None,true and retain all existing cache/panic checks. Lower refresh callers20487/20738/20799/21515/21536/21559/21593/21617 retain their existing None adapter in this bounded selected-save amendment. No selected canonicalization edge reaches those edit entry points. Their independently approved full F405 contextual edit migration remains a separate required implementation item, not an authorization to drop a future available parent. All Control calls remain unchanged pure raw recursion.",
  "source_epoch": "Exact pinned Source13 Native and Source10 lower text, Source9 Control. Some review prose line offsets differ by2 from the pinned text file; this index uses actual pinned lines22162/22171. No moving Source14/15 file is used."
}
```

### Adopted callable and evidence contract: ORACLE-EXITS-AMENDMENT3.json

```json
{
  "status_expression": "Inline only: capture.is_none_or(|capture| capture.check_refusal().is_ok()). No new forwarding helper, public status hook, allocator assumption or error-string comparison. None performs no status call.",
  "same_parent": "All fresh reads/writers use the caller actual Some parent. check_refusal borrows it without finish/reset/reseed/refund. Existing without_staging_work/without_reopen_work/CanonicalBlockProofOff extents stay, suppressing only their old diagnostic work and never Body work.",
  "primary_entry": "At actual opaque selector30776, flush_document_to_package_in35772 and main_part_with_body_spans34383 entry, retain actual clear status before primary selection. After the selected primary proof/cached predicate and before each actual reference, retain its actual clear status. Do not call a typed predicate again for status or branch identification.",
  "inline_proved_sites": [
    {
      "line": 30803,
      "assert_line": 30804,
      "primary": "proved_document_matches result at30799",
      "old_continuation": "return same proved bool into old selector, no new helper Result"
    },
    {
      "line": 35793,
      "assert_line": 35794,
      "primary": "existing retained parsed model at35790",
      "old_continuation": "return old parsed==current bool at35800"
    },
    {
      "line": 35808,
      "assert_line": 35809,
      "primary": "proved bool at35804",
      "old_continuation": "same proved bool at35815"
    }
  ],
  "proved_policy": "Retain actual fresh parse and .ok() once at each site. Snapshot actual status immediately after it. With None execute exact old assertions. With Some compare the old model/bool operands only if entry, primary-before-reference and reference-after statuses are all clear. Otherwise no semantic equality is inferred, no assertion panic is raised for incomparable resource states, and the same old selected primary value continues. Never convert a formerly swallowed reference error into an earlier escaping error.",
  "kept_helper": {
    "signature": "(kept:Option<&Parsed>,source:Option<&[u8]>,current:&CT_Document,capture:Option<&ParseCaptureWork>,primary_clear:bool) -> (); fresh contextual read is always attempted for existing Some(source), cache access remains .get() only, no early Result propagation",
    "order": [
      "Caller snapshots actual primary status and invokes helper in same old diagnostic suppression extent",
      "Helper snapshots status before source.and_then actual contextual fresh parse, retains .ok(), then snapshots status after it",
      "Compute old fresh_matches without new reader or cache initialization",
      "Read kept.main_document.get() exactly once as old; never call main_document()/get_or_init",
      "With None or all Some statuses clear, retain exact cached-versus-fresh equality then fresh_matches assertion in original order",
      "If resource-incomparable, still perform actual fresh read and cache peek but do not treat .ok() None as semantic mismatch or proof. Return unit and leave refusal sticky for approved outer boundary"
    ]
  },
  "span_oracle": {
    "source": 34405,
    "policy": "Keep each primary span/block assertion at34394 unconditional because it compares already-produced primary ranges and bytes. Then always attempt the actual contextual public span writer in its old location. Retain if-let-Ok. If Ok and None or all actual primary/reference statuses clear, run public child count and per-child nonforeign-word comparisons unchanged. If Err, retain old catch. If nonclear, do not compare affected reference facts, leave sticky refusal. Return same old primary tuple and let actual outer boundary enforce refusal."
  },
  "error_boundary": "All new proof comparisons and helper return unit, preserving old bool/Option decisions and subsequent old fallible operations. The approved canonicalization/reopen helpers retain their existing refusal-aware Result contracts from amendment1/2. No new error escapes from an old .ok()/void proof site. A genuine primary old Err that later escapes is returned unchanged. If the complete selected operation otherwise succeeds, its approved Some/owned success gate refuses before return/install/publication. A nested old Result success is never advertised as resource-qualified proof.",
  "work_units": "Reuse the six actual check_refusal observation fields exactly. Each newly specified actual status call counts one attempt and its actual clear/refused/unavailable branch plus actual returned error String bytes/capacity. No constant per proof, new quota or invented multiplicity. Actual reached fresh typed reads/writers retain their existing parse/write/namespace work and failed-prefix debit.",
  "prior_oracles": "assert_same_reopen and assert_same_canonicalization retain their full amendment1/2 signatures, actual producer order, Some status/error priority and None behavior unchanged. This extends that policy family to the remaining fresh proof sites without reducing either prior oracle.",
  "unchanged_metadata_oracles": [
    {
      "sites": [
        13891,
        13980
      ],
      "producer": "modeled_owner_spans -> modeled_owner_piece_spans: NsReader event/namespace/span scan, no typed Word model construction or namespace insertion"
    },
    {
      "sites": [
        14032
      ],
      "producer": "xml_relationship_ids_in_order_with_bindings -> xml_relationship_ids_in_collection_range: actual NsReader attribute scan, no typed owner or namespace output"
    },
    {
      "sites": [
        30846,
        30879,
        35868,
        35899
      ],
      "producer": "nested_modeled_namespace_owners -> modeled_owner_spans -> namespace_owners_from_spans/namespace_owner_markers: actual raw namespace/identifier scans, no CT_Document/CT_P reader/writer"
    },
    {
      "sites": [
        32309
      ],
      "producer": "unchanged-package Arc storage identity assertion, no reader/writer"
    }
  ],
  "excluded_nonselected_assertion_entries": "saves_as33415 and TemplateMainWriter::prove_scoped_main_source11900 are independent entry/explicit scoped-template paths, not invoked by ordinary to_bytes templateNone or the selected full-reference templateNone continuation. Do not label their actual typed operations terminal or claim them qualified here. Their existing approved scoped/full F405 gates remain. Ordinary selected lower cache/namespace assertion sites above are included, not excluded by suppression."
}
```

### Adopted callable and evidence contract: CASES-AMENDMENT3.json

```json
{
  "execution": "All cases prospective UNRUN, no source edit/Native grant. Preserve C1-C8 and all prior profiles byteexact. Use the completed same contextual transport and same fixed fixture for future OLD/GREEN, varying only comparison policy.",
  "C9_kept_actual_selector": {
    "carrier": "Existing Native document test debug_reference_main_parse_peek_does_not_warm_or_hide_failure, add ordinary test case in same carrier module, retain all old assertions",
    "literal": "Exact C2 344-byte literal from FINITE-CASES-AMENDMENT1.json, no edits or extra parts",
    "setup": "Use exact old package ZIP/open sequence. Verify actual retained parsed slot/model/part pointers and initial cache state before selected capture acquisition. Do not call the primary selector twice as a branch probe. Invoke actual opaque_relationship_ids_from_serialized_story(&[]) with the new Some operand, not only the direct debug helper.",
    "fixed_candidate": "Distinct existing amendment2 profile1084 genuine same-held-main reads, B859/L106516, demand98 each, leaves284 before selected producer prefix. Actual read loops use the original held main bytes and same parent, no quota assignment. The complete selected prefix can include more than the two known frame outputs. Exact first nonclear site and intended reference reach remain ordinary qualification operands, not facts.",
    "branch_acceptance": "Actual model_kept Some path must be established from actual retained input/initialized model and reached opened_main_still_serializes result. Require real reference parse at10634 through actual caller30824, real sticky resource refusal there, no panic and no warming of a previously cold shared main_document slot. No direct helper-only success closes this selector case.",
    "positive_and_mismatch": "Same exact fixture zero pre-spend with Some preserves old healthy proof. The old stored-None and genuine changed-model panic tests remain for None. Add clear Some partners for those exact existing mismatches; both retain genuine assertion failure, not a resource error."
  },
  "C10_proved_actual_selector": {
    "literal": "Same unchanged C2 fixed main",
    "setup": "Before the selected experiment, build an actual source-block proof via the existing source_blocks/source_blocks_in and qualification producers against the exact held main/source/current model. Keep original byte/ownership conditions. A matching-by-value forged record is forbidden. Use the existing real clone_for_debug_reference cache-clearing operation, then carry only the actually produced and source-qualified record. The capture is acquired from the original held staging forest before this debug clone, exactly as the real reference receives the original operation parent. Cache clearing never reseeds that parent or adds generated output to B.",
    "fixed_candidate": "Same B859/L106516 and1084 actual lower held-main reads leave284 before actual selected proved prefix. No guessed additional credit for record/model or output. If real proof qualification cannot produce Some(true) for this exact literal, classify setup unavailable and retain Q1759 qualification pending. Do not mutate the literal or install a fabricated success flag.",
    "branch_acceptance": "source_kept/model_kept absent on the actual debug clone and actual source-qualified main_part_blocks present. Must reach proved_document_matches at30799 returning Some(proved) and fresh typed read30803 refusing on same parent. Require no semantic panic; unchanged proved branch value continues and actual enclosing Result success gate ultimately refuses. A fallback parse30816 or earlier refusal is setup/prefix classification, not this discriminator.",
    "healthy": "Zero pre-spend Some and original None partners preserve actual clear fresh-versus-proved assertion and real reader work."
  },
  "C11_flush_family": {
    "carrier": "Existing unchanged_main_staging_preserves_save_bytes_and_error_order and debug_reference_save_and_reopen_leave_original_memos_untouched carriers",
    "inputs": "Reuse exact C2 and C6 literals/profiles without retuning. Exercise actual kept35783, retained-parse35793 and proved35808 selected branches using genuine existing memo/cache preparations. Preserve original cache/identity/old-error fixtures.",
    "acceptance": "The reached actual reference must execute with Some; a late sticky refusal returns ordinary outer refusal rather than assertion panic, old primary escaping Err remains exact, original live document/cache/install remains unchanged on failed outer save. Healthy Some and None preserve original semantic assertions. Extra setup producer multiplicity and exact late-refusal branch reach are explicitly unqualified until ordinary execution."
  },
  "C12_bookmark_projection": {
    "carrier": "Existing F298 authored bookmark remap test family around Native106370, retain original eager-versus-lazy/raw-marker checks",
    "inputs": "Existing exact authored/remap fixture and mapping HashMap::from([(early,late),(late,early)]), including out-of-writer-position raw bookmark marker. Add actual nested Control marker partner using existing Control inputs. Preserve all old literal/id/position operands.",
    "acceptance": "Healthy Some must traverse actual marked short circuit, borrowed predicate if reached, lazy detach only when old predicate true, raw recursive marker changes, contextual paragraph writer and actual consumed-start typed reparse. Both swallowed projection-writer error and reparse error retain old bool/Option behavior while actual parent stays sticky until outer success gate. Assert no extra projection when raw predicate short circuits. Ordinary None produces old output and bools. No runtime count asserted yet, no constructor or test success substituted for real projection branches."
  },
  "remaining": "Only actual ordinary branch/producer multiplicity/held-slot/runtime qualification is pending. This packet does not claim RED, passing tests, complete LOCAL, complete F405 or source implementation. Earliest prefix/setup failures stay classified rather than waived."
}
```

### Immutable selected source indexes

The full1127-row occurrence index and later caller supplements remain mandatory rebind evidence in .claude/scratch/F-X405-Q1757-debug-reference-direction1-20261201. Packet manifest identities are originald3c95bb55d1b4d38ff5999ce883f02433a55152932c15d5f80771a0d48486898, amendment1 2d01c49f9b442021990457eb8f31fd8d4c1089e567f355b0c41ab66a7d7e4d69, amendment2 11adcf62500266a718505de24de4a4c77cf0318a6e49c499c4e5a58d7ff41ff3 and amendment3 e47de9ae617edef97e0ff3b7fd7f4b310398555cfcfe00ad30fb0b2344def9cf. All members authenticated at adoption. None of the prior runtime failures or profiles is overwritten.


## Q1777 adopted namespace attribute producer amendment, 2026-12-01

Root adopts the complete bounded proposal below after the genuinely independent contract pass 1 reports zero defects, zero smells and zero nitpicks. The prior approved contract remains intact. This selects an additive actual output operation and its explicit tests, API and HLD obligations. It supplies no compilation, runtime, provider completion or final acceptance. Existing C10 and C11 qualification debt remains. The implementing owner must acknowledge this exact new canonical revision before applying the API.

# F405 Q1777 actual namespace attribute producer boundary

Prospective proposal only. The author owns F405 implementation, not an independent approval. Current adopted eeb contract does not yet authorize this additive public endpoint. Source18 failed CHECK is compiler evidence, not semantic RED. Source19 safe Native repairs leave both private debit calls unchanged and still uncompiled. No lower visibility, public API or Q1777 caller has been applied.

## Actual gap and selected operation

Frozen Source18 Native document.rs:6075-6081 and6112-6118 escape each selected missing declaration using the existing escape_word_attribute, compute name length plus escaped value length plus4, call lower pub(crate) admit_namespace, then push that actual attribute. Source18 lower document.rs:6611 keeps that numerical debit crate-private. The Native calls cannot compile across the crate boundary. Making the debit public would expose a charge-only API rather than the actual producer and is rejected.

Select one additive #[doc(hidden)] public method in the existing impl ParseCaptureWork of lower document.rs:

```rust
pub fn try_push_preescaped_namespace_attribute(
    &self,
    element: &mut quick_xml::events::BytesStart<'_>,
    declaration_name: &str,
    escaped_value: &str,
) -> crate::Result<bool>
```

The concrete Result is the existing lower OxmlError result. Ok(true) means exactly one actual push completed. Ok(false) means only checked length arithmetic overflow, no debit and no mutation. Err is the actual existing Body refusal/unavailable error before any push. This explicit overflow discriminator preserves Native's existing Error::Other string without introducing an error type, a callback/generic or error-text classification. The boolean is not a quota/refusal predicate or permission. No numeric amount is supplied or exposed.

The method computes declaration_name.len().checked_add(escaped_value.len()).and_then(add4). On overflow return Ok(false). Otherwise invoke the existing private admit_namespace with that derived amount, release its state lock as the old call does, and execute the actual element.push_attribute((declaration_name.as_bytes(), escaped_value.as_bytes())), returning Ok(true). No second writer, Reader, namespace scan, parse, replay, getter, owned copy of either argument or escaping operation is added. This is the substantive actual output operation shared by the two existing Native producers, not a forwarding-only debit wrapper. Lower byte emission remains quick_xml's same push.

## Name validation, escaping and old Results

The endpoint takes the same prevalidated declaration name and preescaped value as the existing producer. It does not add stricter QName/URI/duplicate validation. Native apply_namespace_declarations at3365-3386 already visits actual attributes, propagates their old parse/UTF8/decode errors and selects names equal to xmlns or beginning xmlns:. Existing owner matching at5598 onward and conflict selection at6040 onward execute first. Keep that exact accepted domain, including old alias/default-prefix handling. This public output helper has the same syntactic input responsibility as BytesStart::push_attribute. Its arguments confer no Source authority or metadata qualification.

Native retains its actual escape_word_attribute at lib.rs:186-191: pinned quick_xml escape then tab/LF/CR decimal references. It calls this once before the new method, in the same loop position as now. Do not escape in lower or validate by reparsing. After Ok(false), Native returns exactly Error::Other("namespace replay declaration byte overflow".into()). After Err, the existing Error::from(OxmlError) propagation preserves Body refusal/unavailable. There is no mapping by matching an error string. Earlier namespace conflict, source-range failure, escaping/allocation behavior and old I/O errors keep their order. A refused attribute never reaches push or any following writer call. Successful pushes precede the same compose_sources/active_event/write_event or direct writer.write_event. No finish/check_refusal is substituted for admission.

## Both producers and complete callers

Both replacements are confined to replay_nested_namespace_declarations_in. For Some(parent), call the new actual push and map false to the existing Native overflow error. For None, retain the old direct push with no checked-length/account/helper call and no new allocation/work.

1. Source/recipe branch at6065 onward retains BytesStart::new("x"), real input_range lookup, attributes.as_ref()[1..], compose_sources with the current source and generated declaration bytes, actual active_event, write_event and retained event lifetime. The helper appends to this very attributes buffer.
2. Direct branch at6111 onward appends to the existing actual borrowed event element after selection and escaping, before the unchanged Start/Empty writer. No shell or Source recipe is invented.

There are three production callers of the shared replay: ordinary with_spans facade5485 passes None. Selected opaque_relationship_ids_from_serialized_story30988 passes actual optional parent and deliberately discards the retained-owner boolean for its existing Vec consumer. Selected flush_document_to_package_in36046 preserves both bytes and has_retained_owner for its old policy. Four direct tests at127343/127395/127481/133882 pass None. The ordinary replay facade calls the with_spans facade. All call operands/Results remain unchanged except the two actual attribute pushes. No other publisher, caller or API requires migration. CURRENT-SITES.json pins full signatures/arguments and both producer excerpts to the actual frozen Source18 epoch.

## Ownership, work, compatibility and directed controls

The method borrows the same parent and output for one push. It neither clones, retains, finishes nor creates a parent and stores no lifetime in the output. One checked amount and one private debit remain per actual appended attribute. Count precisely name bytes + escaped value bytes +4 for space, equals and two quotes. Actual output allocation/copy remains BytesStart's existing buffer growth. Do not claim capacity is an exact allocator bill. Allocation failure and prior debit retain their old behavior. If an actual later attribute fails, prior successfully appended/debited prefix remains charged. No refund, new ceiling, allowance or Source credit. Existing source/recipe observation work continues to observe the same actual copies. No new observer/global registry or invented zero work.

Required lower tests in the existing document module use a real input/model parent and actual BytesStart: healthy exact appended declaration/output/delta, default and aliased names, preescaped quote/ampersand/tab/LF/CR byte agreement with the existing direct producer, real repeated appends to actual finite refusal, unchanged output on sticky/refused attempt, genuine independent healthy parent and prior successful prefix preserved before a later refusal. No numeric/debit setter or charge-only test. Checked overflow is statically exhaustive on the actual three checked additions, not fabricated impossible slices or an unsafe allocation claim.

Required Native controls use real current nested owners and the same original XML: Some recipe and Some direct branches both append at least one genuinely missing declaration, exact selected output/custody and retained-owner behavior agree with None. Real same-parent refusal blocks the actual push before later I/O. Old conflicting declaration and invalid serialized source-range errors win at their old stage. Failed pending attribute does not erase a prior charged prefix. Existing no-target/alias/default/foreign/opaque/entity and actual copy-ledger controls remain. No fixture substitution, new ENV/filter or expected-output learning. All are unrun source obligations until actual ordinary qualification. Existing Source18 foreign-word control remains unqualified until its body actually passes.

This is a visible additive Rust parser-metadata/work API despite doc(hidden). Existing admit_namespace stays pub(crate), every old public signature stays exact, no new type/module/file/trait/generic/flag. Disclose in F405 HLD5:03 owner/cross-crate producer boundary,04 output/namespace/old errors and work,10 additive hidden Rust API compatibility,12 real producer/failed-prefix tests,14 true F405 scope and remaining gates. No Python signature, release version or completed-provider claim follows. Root adopts the bounded amendment only after different changed-contract assessment. Source19 must then implement the actual push and all required controls, freeze/review/typecheck separately. No current compilation, Native or LOCAL success is claimed.


## Q1776 adopted distinct C10b fixture amendment, 2026-12-01

Root adopts the complete distinct C10b fixture and profile below after the genuine independent changed-contract pass 1 reports zero defects, zero smells and zero nitpicks. This selects only prospective ordinary tests in the existing Native carrier. The original fixed C2 input, old C10 history and all old profiles remain immutable. Original ineligible-source Some and None fallback success is separately required. No production eligibility, parser, API, budget or F394 expansion is selected. Corrected-source rebind and actual creator, held-slot, cached primary and failed-reference qualification remain mandatory. No runtime outcome, RED, LOCAL or provider completion follows. The implementing owner must acknowledge this exact revised canonical contract.

# Q1776 proposed distinct C10b static-input qualification

This is a normal design-author amendment for different review and Root adoption. It changes no canonical plan, source, runtime controller or current test. C10b is a distinct prospective fixture. It does not prove the original C2/C10 case, or select a broader source-record domain. The selected refusal policy and public input acceptance remain unchanged. Source18 is the proposed transport reference epoch, not a compile or runtime success claim. The parent-supplied Source18 affected review is clean but was uncompiled at task assignment. Corrected-source rebind and separate ordinary execution authorization remain mandatory.

## Preserve and repair the original C10 obligation

Original344B C2, its literal, held-owner assumptions, Source13/Source17 history and1084/414/1086/1085 profiles remain immutable evidence. Q1776's independently confirmed exclusion is an optimization-setup mismatch, not a product input-eligibility defect. The original body-local q/x source is still ordinary valid input. No production eligibility condition is relaxed and no F394 domain is added.

Prospective implementation in the existing Native document test carrier should replace the known-wrong C10 `expect(Some record)` setup with an explicit `source_blocks(original,None).is_none()` assertion for that original fixed input. Preserve the old body and its assertion text in sealed Source17 history. Continue through real cold candidates using that same original source and actual `opaque_relationship_ids_from_serialized_story` fallback, once with a genuine newly acquired Staging Some parent and once through ordinary None. Both must succeed with their old semantic result, actual kept OPC bytes and independent normal reopen acceptance. Finish the real Some owner clear. There is no early return, skip, discarded Error or passing positive-record assertion on the ineligible source. These fallback controls make the unavailable optimization explicit while preserving ordinary input success. They do not acquire credit for original ProvedSome or its negative profile.

## Distinct static input and creator

C10b-FIXTURE-PROFILE.json fixes a624B UTF-8 literal, with no trailing newline. It begins the actual declaration `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`, then a `w:document` root declaring w, r, mc, wp and w14 in that order. Body is exactly `<w:body>`, without attributes or declarations. The single table starts `<w:tbl xmlns:x="urn:fx405:opaque">`. Row/cell/SDT/paragraph/run/text names use w. The SDT initially has no declaration, contains the ordinary paid paragraph and then `<x:opaque/>`. No generated writer output is fed into a new package or used to fund a capture.

Use the existing genuine package creator sequence in the same Native carrier: `OpcPackage::with_main_part`, set only this fixed literal as word/document.xml, actual package write_to_buffer, then actual `Document::from_bytes`. Require actual retained read-from-bytes state, exact held OPC bytes, typed single table/row/cell/SDT/paragraph, paid display, no Field/bookmark/tab owner, no notes/comments/glossary/header/footer and no preexisting main-part record. These are asserted premises, not permissive fallback branches.

The static frame follows lower document.rs16596 and16840 to16873. Root `r` and `mc` are emitted by the writer and omitted from the stored extra namespace vector by16299 to16331. The stored wp and w14 declarations are replayed in their original order. Explicit w14 keeps conditional root declaration processing inert. The namespace-only table x declaration is not retained as a root-attribute record by text.rs1090 to1203, but supplies the actual ancestor x binding to the nested SDT. Keeping it local to table preserves positive contextual reader work without changing the eligible Body frame.

## Actual record and cached-primary path

All Native citations below refer to sealed Source18 document.rs. All lower citations refer to the Source18 SOURCE355-qualified files identified in PINS.json.

1. `source_blocks(&original_arc,None)` at34525 has no existing record. `canonical_source_in(None,None)` at34405 calls `serialized_main_part_in` at34340 and `MainPartBlocks::serialize_in` at13036. `assemble_in` at13228 uses the real body frame, followed by the actual conditional w14 operation. The pinned static declaration/root/body order above makes that canonical head and tail equal the original frame. No inferred parent or by-value model equality supplies Source permission.
2. The canonical child writes the table without its namespace-only x declaration and writes the SDT with its already captured xmlns:x attribute. `proved_document(current,None)` at34775 qualifies this actual canonical record through `parse_one_child` at14369. The serialized SDT's real local x declaration recreates the same typed model and child bytes on the ordinary writer round trip. The empty frame proof at14357 is a real parse/write equality, with no body attributes or content.
3. `source_blocks_in` at34769 therefore passes its exact head/tail comparison. The differing bytes lie within the sole table, so the first/last boundary calculation at34799 to34818 selects the whole actual source table as its replacing child. `read_source_child` at14431 reads this real original table under that exact frame. The source normalizes on write, but contains no ampersand or Field token and its typed owners have no field/bookmark/tab disqualifier. The ordinary resource validator stays in place. Its real emptied and shell writes match at14464 to14475. The method initializes `proved` with exact root/body scopes and the actual parsed child, while `staged` is None because its writer differs from the literal.
4. The returned source record retains the original Arc and full partition at34863 to34869. Require actual successful return and `proved_document_matches(original,current_model,None)==Some(true)` before parent acquisition. Any failure is setup failure, never an alternative passing route.
5. A real `clone_for_debug_reference` at30526 clears parsed/record/scans. Install only the record actually returned above. Its package/model retain the original ownership. `kept_main_part` at36119 now returns None, so the actual selector30826 cannot use either kept-model branch. At30853 it calls `proved_document_matches` on the actual record. Exact scopes and its positive populated `proved` cache make `read_child` at14491 borrow. `reads_anew` is false because no Field token exists and staged is None. `store_empty_namespace_owners` at13733 only uses raw owner/scope scans. It does not execute a typed namespace producer. Thus this actual cached primary has zero positive namespace debit. The method still visits and compares the actual complete child. Equality is read authority only.

This closes the proposed creator/caller/cache mechanism through existing callables. No public API, new producer, reader, writer, parser, permission or source-record eligibility is proposed. The actual assertions above must qualify this static derivation before runtime claims.

## Own held slots and reader debit

This fixture has its own census. It does not inherit859,98 or1086 from C2. The detailed literal/vector/slot index is in C10b-FIXTURE-PROFILE.json.

`field_body_work(Staging)` in frozen field.rs1062 selects no related story and adds the actual main OPC Arc once. `ParseCaptureWork::for_document` at lower document.rs6508 uses the current CT_Document, empty notes and that selected Arc. Acquisition at6139 to6183 counts owner/member slots separately, including identical context vectors in distinct members. The model does not acquire the cached proof, canonical writer bytes, package metadata or generated closure as extra input.

| Actual held owner/member | Bytes |
| --- | ---: |
| Document extra namespace keys and values: wp78 and w1461 | 139 |
| SDT extra namespace key xmlns:x and value | 23 |
| SDT word_prefixes encoded contexts | 347 |
| SDT content_word_prefixes distinct encoded contexts | 347 |
| SDT raw opaque root slot | 11 |
| Original held OPC main Arc | 624 |
| Total B | 1491 |

The two actual prefix vectors each contain encoded w63, bare w1, encoded r70, mc63, wp74, w1457 and x19. `numbering::word_prefixes_at`675 retains encoded namespaces, including non-Word bindings. The real x closure on the parsed SDT replaces the inherited x entry with the same final entry. Content has no new namespace declaration. Control acquisition at content_control.rs1333 to1347 includes both vectors. Empty paragraph/root/property/run slots, absent grid/section/notes/stories and namespace-only table/row/cell roots contribute zero. Typed paid text is not a raw namespace input slot. Model bytes867 plus the624B original OPC input give B1491. The admitted multiplier is W_NS.len()+64 =124, so L184884. No numeric capacity getter or quota-setting hook is introduced.

One actual `CT_Document::from_xml_with_body_work(original,parent)` follows lower document.rs16234 through Body table dispatch15799, then actual table/row/cell owner bindings into the nested SDT branch at table.rs3803 to3835. The only actual owner-local external binding is x. Namespace-only owner roots keep no record, so `bindings_outside_retained_root` at text.rs31593 retains that physical x operand. `raw_with_external_bindings_and_map`32210 finds exactly the x use in x:opaque. The real SDT root receives one x declaration at32536 to32614. Its reservation is key7 + delimiters4 + URI16 =27. The semantic URI has no escaping expansion. The owned output includes old raw bytes, but only the new namespace declaration is namespace debit. The reservation27 occurs once, before output allocation at32595. No q alias exists. The root r/mc/wp/w14 declarations are inherited parsing context and held model context, not additional local owner bindings. All other actual finishes/checks for this literal add zero positive namespace bytes. Therefore D27 is specific to this source and actual parser path.

## Proposed finite C10b qualification

The proposed distinct profile is6847 successful actual full contextual reads of the unchanged624B OPC source on one genuine parent. Each must return the complete typed model with the same real control premises and clear old result. Drop each temporary result before the next read. Do not store generated buffers or enlarge the held forest. The fixed debit is6847*27 =184869, leaving15 of184884. This count is source-derived before any execution.

Require parent clear at acquisition and after all reads. A direct existing `record.proved_document_matches(original,current_model,Some(parent))` must return Some(true) and leave the parent clear. It verifies the same actual cached predicate that the unchanged selector then invokes. This is an ordinary predicate invocation, not a status-only replacement in shipping code. No fixture/model/cache mutation occurs between those calls.

Call the actual selector with empty modeled relationship candidates, the cold candidate and that same Some parent. Its actual cached primary must remain true, then its actual fresh reference at Native30861 reaches the reservation27 with only15 remaining. The failed reservation sets sticky refusal without charging past the limit. It is not a semantic disagreement or a new reader. No reference is skipped, paused work exemption added, or old Error discarded.

The GREEN policy must avoid panic on this incomparable fresh result, preserve the selector's old successful relationship result and held package/model bytes, and reject final success at the real parent.finish. The selector itself historically returns the proved result and is not the independent root's finalizer. A missing reference would leave finish clear and fail this discriminator. The healthy Some partner and ordinary None partner must actually produce the same old successful relationship result and clear semantics. The original known-ineligible fallback controls remain separate.

Future OLD and GREEN use this same completed transport and fixed C10b fixture/profile. The only OLD delta restores the old unconditional equality assertion at Native30863 for this same actually executed reference. With a true proved primary and actual refused fresh parser, the old assertion is expected to panic. GREEN keeps the selected refusal-aware assertion policy and returns through the old continuation, then real finish refuses. This is prospective expected behavior, not an observed OLD failure. Ordinary setup failure, compiler failure or an earlier refused repeat cannot be labeled semantic RED. Preserve old primary Error priority, None behavior, actual reference execution and all other selected save/oracle obligations.

C11 remains separate debt. No C2 near-limit claim is repaired or waived by C10b. No source eligibility change, broader acceptance contract, HLD expansion, runtime tuning, quota setter, new private controller or helper framework is proposed. After different independent review, Root adoption and current corrected-source rebind, the normal implementation author may place these ordinary tests in the existing Native document.rs test carrier. Separate ordinary execution permission is still needed.

Author END. All figures and outcomes above are static derivations or prospective obligations. No runtime was executed and no canonical source, plan, HLD, status or progress file was changed.


### Adopted C10b static literal and complete profile

The historical proposal status inside this immutable JSON records its authored epoch. Root adoption selects the exact prospective literal and static derivation, without asserting execution.

```json
{
  "status": "PROPOSED static input, UNSELECTED, UNEXECUTED",
  "name": "C10b624",
  "literal_utf8": "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\" xmlns:wp=\"http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing\" xmlns:w14=\"http://schemas.microsoft.com/office/word/2010/wordml\"><w:body><w:tbl xmlns:x=\"urn:fx405:opaque\"><w:tr><w:tc><w:sdt><w:sdtContent><w:p><w:r><w:t>paid</w:t></w:r></w:p></w:sdtContent><x:opaque/></w:sdt></w:tc></w:tr></w:tbl></w:body></w:document>",
  "literal_bytes": 624,
  "literal_sha256": "19b5ebfeba95d2d22ee4a93640d0b1e0701229d07cdbd8a2590d95f7a643737b",
  "source": "literal derived from pinned XML writer rules, not writer-generated or runtime-captured input",
  "root_declarations": [
    [
      "w",
      "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    ],
    [
      "r",
      "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    ],
    [
      "mc",
      "http://schemas.openxmlformats.org/markup-compatibility/2006"
    ],
    [
      "wp",
      "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
    ],
    [
      "w14",
      "http://schemas.microsoft.com/office/word/2010/wordml"
    ]
  ],
  "body_declarations": [],
  "table_declarations": [
    [
      "x",
      "urn:fx405:opaque"
    ]
  ],
  "sdt_source_declarations": [],
  "document_model_contexts": [
    {
      "name": "xmlns:wp",
      "value": "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
      "name_bytes": 8,
      "value_bytes": 70,
      "bytes": 78
    },
    {
      "name": "xmlns:w14",
      "value": "http://schemas.microsoft.com/office/word/2010/wordml",
      "name_bytes": 9,
      "value_bytes": 52,
      "bytes": 61
    }
  ],
  "sdt_prefix_vectors": {
    "word_prefixes": [
      "\u0000w\u0000http://schemas.openxmlformats.org/wordprocessingml/2006/main",
      "w",
      "\u0000r\u0000http://schemas.openxmlformats.org/officeDocument/2006/relationships",
      "\u0000mc\u0000http://schemas.openxmlformats.org/markup-compatibility/2006",
      "\u0000wp\u0000http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
      "\u0000w14\u0000http://schemas.microsoft.com/office/word/2010/wordml",
      "\u0000x\u0000urn:fx405:opaque"
    ],
    "content_word_prefixes": [
      "\u0000w\u0000http://schemas.openxmlformats.org/wordprocessingml/2006/main",
      "w",
      "\u0000r\u0000http://schemas.openxmlformats.org/officeDocument/2006/relationships",
      "\u0000mc\u0000http://schemas.openxmlformats.org/markup-compatibility/2006",
      "\u0000wp\u0000http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
      "\u0000w14\u0000http://schemas.microsoft.com/office/word/2010/wordml",
      "\u0000x\u0000urn:fx405:opaque"
    ],
    "each_bytes": 347
  },
  "held_slots": [
    {
      "owner": "Document",
      "member": "extra_namespaces",
      "bytes": 139
    },
    {
      "owner": "Control",
      "member": "extra_attributes namespace bag",
      "bytes": 23
    },
    {
      "owner": "Control",
      "member": "word_prefixes context strings",
      "bytes": 347
    },
    {
      "owner": "Control",
      "member": "content_word_prefixes context strings",
      "bytes": 347
    },
    {
      "owner": "Control",
      "member": "RootSlot::Raw x:opaque",
      "bytes": 11
    },
    {
      "owner": "selected original OPC Arc",
      "member": "SharedRaw original main part",
      "bytes": 624
    }
  ],
  "model_bytes": 867,
  "B": 1491,
  "L": 184884,
  "D_one_read": 27,
  "repeat_count": 6847,
  "spent": 184869,
  "remaining": 15,
  "primary_namespace_debit": 0,
  "first_refusal": "one actual fresh-reference raw_with_root_bindings_and_map_in reservation27, with15remaining",
  "runtime_qualification": "all premises and every repeated read must actually pass before any RED/GREEN claim"
}
```


## Q1788 adopted distinct C9b kept-primary fixture, 2026-12-01

Root adopts the complete bounded proposal and static profile below after a genuinely independent changed-contract review reports zero defects, zero smells and zero nitpicks. Preserve the entire prior approved contract. The original fixed344 input, all old profiles and actual primary-refusal history remain immutable. This amendment requires original-case primary refusal, outer rejection and healthy input controls, and separately owes the kept-primary/fresh-reference proof through distinct C9b. No runtime, OLD sensitivity, product or provider completion follows. Current source rebind and implementing owner acknowledgment are mandatory before its tests. No parser, writer, cache eligibility, operation schedule, API, Source, account or budget is changed.

# Q1788 distinct C9b complete static fixture and profile proposal

Normal design-author amendment for different independent assessment and separate Root adoption. This packet changes no canonical plan, source, progress, story state or runtime input. It is not an independent review or a second tracked plan. Current Root canonical712936B/bc3cb528 and actual Source24 Native2affb105 govern the documentary rebind. The Source24 batch's actual16PASS/2FAIL is immutable evidence, not a new run. This proposed C9b is unadopted and unexecuted.

## Exact distinct literal and held input

C9b-FIXTURE-PROFILE.json fixes a409-byte UTF-8 literal, no trailing newline, SHA-256 ca7f1d81ce0fa3732d22a0292b26844c7af1a18f6bc55185087def6cca6b58f0. It is the independently authored original344 structure with only an explicit xmlns:w14 declaration on w:document, after xmlns:w. It has no XML declaration. The actual Body retains its q then x local declarations, the same q table/row/cell/SDT/paid paragraph and x:opaque raw root slot. No emitted writer output is read back as a new input. No extra part, Field, note, comment, glossary, header or footer is introduced.

Use the existing real minimal OpcPackage::with_main_part, set this literal as word/document.xml, write_to_buffer and Document::from_bytes sequence. Assert exact held OPC bytes and read-from-bytes opening, sole actual package part, original body content/type shape, one table/row/cell/SDT, actual paid paragraph/run/text, no Field/tab/bookmark disqualifier and absent related stories. Main_part_blocks and scans.frame remain absent, as in the original fixture. Do not remove the actual opening's independently created scans.serialized writer record or the retained model memo.

The actual CT_Document extra_namespaces contains the single stored xmlns:w14 pair, key9 plus URI52 =61. The inherited w declaration is not stored as an extra pair. Body.root_attributes remains the exact original local q/x120-byte record. Root w14 is inherited input context, not an extra local Body declaration. The actual parsed SDT's q/x extra namespace bag remains90 bytes, its raw x:opaque slot11, and each of its two DISTINCT retained prefix vectors grows from147 to204 by one encoded57-byte w14 binding. Each vector is encoded w63, bare w1, encoded w1457, encoded q63, bare q1 and encoded x19. No additional bare w14 alias exists because its URI is not Word's namespace.

The model census is61+120+90+204+204+11 =690. Add the actual selected original OPC Arc409 ONCE for B1099. The multiplier remains W_NS.len()+64 =124, giving L136276. F:1062 field_body_work(Staging) selects no related story and the genuine held main Arc. L:6508 for_document acquires the actual model plus that selected Arc. Distinct member slots count separately. Cached writer bytes, Parsed, canonical serialization proof, a future frame buffer and the temporary repeated reader result are not extra held input. No capacity getter, setter, new observation API, account renewal or allowance is selected.

Every actual fixture/storage assertion must qualify this classification. The source-derived prefix vector lengths and exact Root record law remain in their actual owning lower modules. Native tests may not assume private dependency cfg(test) observations are available or expose a new public observer merely to inspect this census. Failure of any required storage or admission premise returns to Root as setup failure without changing the literal or count.

## Actual opening record and one-frame primary

N:33068 already calls the substantive MainPartBlocks::serialize_in during the genuine successful opening. N:33081 retains its actual normalized writer proof and nonempty-head block record, N:33123 installs the real opened model memo and N:33192 stores the actual writer record in scans.serialized. This is the canonical writer record for those actual model bytes, not a source_blocks proof for the original raw frame. The raw literal does not need to equal canonical writer output. Require actual serialization_proof Some, scans.serialized Some, unchanged complete opened model and real record/current-item equality before parent acquisition. Inspect these existing private fields without emitting a funded frame, invoking the primary or constructing a replacement record.

The real opening writer emits its fixed declaration/root/body frame. Explicit model w14 is stored among extra namespaces and replayed by the current root writer. It makes conditional root w14 handling inert. Thus the actual current frame is exactly the frame used by its own opening writer record. The unchanged plain table is reusable by value and contains no Field words. Its staged item is the actual opening model clone, not an invented input. Require these concrete existing record premises and actual expected complete writer proof, not a fabricated true flag.

opened_main_still_serializes at N:31154 checks actual retained package, namespace correspondence and already initialized opened model. Its main_document access reads that memo, not a new parser. serialized_main_part_matches at N:34321 calls the existing record.writer_bytes_match at N:12994. The method still emits a complete actual Body frame FIRST, then checks model w14, head/tail, actual child count/reuse/staged values and every expected writer byte. This fixture meets the existing explicit-w14 condition, so a genuine true primary returns after this one98-byte frame. Neither the second writer_bytes_match fallback nor MainPartBlocks assembly is visited. No eligibility check, producer order or cache algorithm is changed to achieve this.

The primary's actual Body frame uses L:16654 and the existing root merge T:1618. With no q/x in the document root destination, its retained Body q declaration costs71 and x costs27. Both are real positive reservations at T:1937 before their attribute pushes. The frame's aggregate is98. No generated root declaration, old Body metadata or frame plan becomes fresh input. No debit from the original candidate is removed or refunded.

## Exact repeated reader and fixed near-limit prefix

One actual CT_Document::from_xml_with_body_work on this unchanged409-byte input follows the same original q table/row/cell/SDT path. The root w14 binding is inherited context and is not an owner-local replay binding. The only body-local q/x bindings required to close the actual q:sdt and x:opaque are q71 plus x27. The same existing raw_with_root_bindings_and_map_in at T:32536 derives their combined98 and reserves it ONCE at T:32595 before allocating output. This is distinct from the writer's separate per-attribute reservations. No extra positive w14 invoice is selected by this input. Preserve the actual parser, alias handling, full typed result and old admission/error order.

Fix N1389 full contextual reads before execution. Each is of the unchanged actual held409-byte main source, on ONE genuine parent acquired from the original fixture. Every read must succeed with the complete same typed model, q/x context, paid paragraph and admitted raw slot. Drop the temporary result before the next read. Require the parent clear initially and after the full fixed prefix. Do not retain extra temporary forests, add input roles, calibrate from observed status or stop early and count that as success.

1389*98 =136122. L136276 minus that real fixed prefix leaves154. The actual primary frame costs98 and must succeed, leaving56. The actual subsequent fresh parser requires the aggregate98 invoice and refuses with56 left. Its failed reservation adds no positive debit and sets sticky refusal. The resulting successful spent prefix is136220. These amounts and N were selected from the fixed source/model path before runtime. A different first refusal, false primary, different actual stored shape or clear final parent is setup/profile failure, never permission to adjust N or claim semantic RED.

## Complete manual qualification and actual selector control

Use one fresh genuine C9b document/account for manual frontier qualification, separate from the actual-selector document/account. Assert the real opening memo is already initialized and save its actual pointer plus model/package/source bytes and the relevant shared memo initialization states using .get(), never get_or_init. Record the real scans.serialized identity and required fields without running writer_bytes_match as a charged probe.

On that manual parent, execute the fixed1389 reads, then invoke opened_main_still_serializes(Some(parent)) exactly once. It must return true and leave the parent clear. Invoke the EXISTING assert_kept_main_document_without_initializing at N:10655 with that same kept source/model and parent, primary_clear=true. It must perform its real fresh parse exactly once, avoid semantic panic under the selected policy, and leave actual parent.finish refusing with the existing Body work error. The genuine opened memo pointer and prior initialization states must remain unchanged. The helper has no Result value to replace an error with and is not this independent owner's finalizer.

Use a SECOND fresh same-literal document and freshly acquired original-input parent for the actual opaque_relationship_ids_from_serialized_story control. Do not reset or reuse the refused manual parent. Save the actual opened memo pointer, package/model and shared memo states first. Execute the exact fixed1389 reads. Call the actual selector once with empty modeled candidates and Some(parent), under catch_unwind only to observe the intended no-panic policy. Require successful empty relationship inventory, exact original package/model/bytes and unchanged original memo pointer/states. Require actual parent.finish to refuse. A skipped real reference leaves the owner clear and fails that final discriminator. A primary that falls back or refuses cannot be credited from its later status alone and must fail manual primary qualification first.

The actual selector at N:30830 obtains its real kept opening, computes model_kept by that one primary, and then invokes the SAME existing fresh-reference helper under its old staging-work pause. Successful primary remains the old true matches result. Its ordinary relationship continuation returns the actual old inventory while the same numeric owner is sticky. No Source is minted and no provider returns a substitute model. The root's actual finish or existing later outer publication must refuse, rather than turn the already returned utility value into final success. Do not remove or exempt the fresh read under the diagnostic pause.

Healthy partners use two further genuine fresh C9b inputs without the near-limit prefix. Invoke the actual selector once with Some(parent) and once with ordinary None. Retain and assert both actual empty inventories and their equality, unchanged package/model/source and memo custody. Finish the actual Some owner clear. Ordinary None keeps its actual existing ownership behavior, without supplying a synthetic parent. Independently normal save/reopen must accept the real healthy source. A Boolean Ok check alone is insufficient. No callback is added or classifier inferred from an error payload.

For future OLD/GREEN, freeze one completed contextual transport, fixture and fixed N. Only restore the old unconditional semantic comparison policy in OLD at the same existing fresh-reference helper. Require genuine setup/true clear primary first. Its actual refused fresh parse is then expected to trigger the old assertion. GREEN must retain the actual fresh execution and old utility result, avoid that incomparable assertion and reject real final success through the same sticky owner. These are prospective obligations, not observed OLD/GREEN, and a compiler/setup failure or earlier primary refusal is not semantic RED. Clear real model disagreements must retain their original panic under both policies.

## Original C9 disposition, input acceptance and custody

The original344/B859/L106516/N1084 candidate remains immutable. Its actual Source24 first frontier is retained as a primary-refusal setup result under Q1788. Keep the old failing expectation and exact original source/test history sealed in Source23. The future original test body's expectation must explicitly acknowledge that real primary frontier instead of falsely claiming fresh-reference-only qualification.

For that original document, require actual valid opened state, kept package/model memo, exact original source bytes, real canonical writer record, unchanged initial memo and absent carried source proof. Acquire a genuine parent, run the fixed1084 full reads and require clear status. Call its actual primary once and require false followed by the real sticky Body refusal. Preserve the source-derived two complete98-byte frames and successful third q71 prefix, with the third x27 refused. The existing primary Result-to-false boundary and all reached work remain unchanged. No new counter setter or inferred fresh-reference execution is introduced.

Then test the real outer refusal on a staging clone using the same refused parent through existing to_bytes_in(Some(parent)). It must return the actual reached Body refusal rather than bytes or a partial publication. Retain the original package/model/live memo identity and original source bytes throughout, and require real parent.finish refusal. This is a refused-owner continuation, not a successful admission, renewed account or refund. Earlier actual old errors retain their exact Result priority. This fixed valid fixture supplies no competing callback or fabricated old error.

Also continue through separate healthy original344 inputs with fresh clear Some and ordinary None. Require actual selector success and the same empty inventories, clear Some finish, exact original model/package/source and memo custody, plus normal save/reopen acceptance. These controls preserve ordinary valid-input behavior. There is no early return, skip or discarded Err replacing the original test with an automatic pass. Its intended fresh-reference-only branch is explicitly unqualified in the original case and is separately owed by distinct C9b. If the old original inequalities/custody observations cannot hold under actual valid setup, preserve the new failure and return to Root, never weaken the result.

No historical C2/C6/C9/C10 input, count, profile or actual failure is overwritten. C10b's actual fixed6847 PASS remains its distinct proved-cache branch. It provides no kept-serialization C9 credit. Original1084/414/1086/1085 profiles and49 hash baselines are immutable. This proposal adds a separately named prospective fixture, not a retrofit of measured capacity.

## Source binding, coverage and remaining debt

Exact file identities and source excerpts are in PINS.json and SOURCE-EXCERPTS.txt. N is frozen Native2affb105 from Source23, still exact in Source24. L is Source24's frozen lower documentfd0096a6. T is its exact lower text246cae7a, archived in Source18. C is the actual Source24 control input6009aa9a archived in Source15. F is the unchanged field acquisition source8c9b0c87 archived in Source14. W and B bind the actual prefix codec and cell/SDT dispatch. These are literal source contracts and static derivations, not current unexecuted output or a new runtime grant.

No parser, writer, operation order, cache eligibility, public signature, F394 domain, private allowance, Source role, broader acceptance rule or API is changed. Existing test carrier document.rs and its ordinary current test module are sufficient after separate Root authorization. No new tracked plan, product module, test binary, public observer, runtime helper or controller is proposed. No current plan/progress/HLD/status edit occurs in this packet.

C11 retained/proved late-refusal and related/live-install profiles, C12 consumed-start reparses, full FieldStories migration, actual75+14 caller edges, detached/deep/setter/layout/Table/HTML/Markdown consumers, work/error/lifetime/storage proofs, HLD03/04/10/12/14, complete21-selector/four-configuration LOCAL, full working microscope, integration/provider ancestry and final Native/Python/Word/schema/hash/resource/API/CI/SemVer/F321/sprint union remain due. Source24 namespace replay's separate actual failure is not closed here. Actual16PASS/2FAIL keeps its source epoch and visited tails only.

Different independent contract review must authenticate the fixed literal, ALL held slots and invoices, genuine opening record/primary path, original failure disposition, same-parent reference/finalizer, both healthy partners and immutable evidence before Root adoption. Source authoring and ordinary execution require separate grants afterward. All proposed outcomes remain unrun. END author proposal.


### Adopted exact C9b static literal and complete profile

The historical proposal status in this JSON describes its authoring epoch. Root selects the exact prospective source and derivation without claiming execution.

```json
{
  "status": "PROPOSED static fixture and profile, UNADOPTED and UNEXECUTED",
  "name": "C9b409",
  "literal_utf8": "<w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:w14=\"http://schemas.microsoft.com/office/word/2010/wordml\"><w:body xmlns:q=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:x=\"urn:fx405:opaque\"><q:tbl><q:tr><q:tc><q:sdt><q:sdtContent><q:p><q:r><q:t>paid</q:t></q:r></q:p></q:sdtContent><x:opaque/></q:sdt></q:tc></q:tr></q:tbl></w:body></w:document>",
  "literal_bytes": 409,
  "literal_sha256": "ca7f1d81ce0fa3732d22a0292b26844c7af1a18f6bc55185087def6cca6b58f0",
  "provenance": "Independently fixed original literal plus explicit root w14 declaration. No generated writer output or runtime measurement supplies input or count.",
  "root_declarations": [
    [
      "w",
      "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    ],
    [
      "w14",
      "http://schemas.microsoft.com/office/word/2010/wordml"
    ]
  ],
  "body_declarations": [
    [
      "q",
      "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    ],
    [
      "x",
      "urn:fx405:opaque"
    ]
  ],
  "sdt_in_source_local_declarations": [],
  "sdt_model_prefix_vectors": {
    "word_prefixes": [
      "\u0000w\u0000http://schemas.openxmlformats.org/wordprocessingml/2006/main",
      "w",
      "\u0000w14\u0000http://schemas.microsoft.com/office/word/2010/wordml",
      "\u0000q\u0000http://schemas.openxmlformats.org/wordprocessingml/2006/main",
      "q",
      "\u0000x\u0000urn:fx405:opaque"
    ],
    "content_word_prefixes": [
      "\u0000w\u0000http://schemas.openxmlformats.org/wordprocessingml/2006/main",
      "w",
      "\u0000w14\u0000http://schemas.microsoft.com/office/word/2010/wordml",
      "\u0000q\u0000http://schemas.openxmlformats.org/wordprocessingml/2006/main",
      "q",
      "\u0000x\u0000urn:fx405:opaque"
    ],
    "each_bytes": 204
  },
  "held_slots": [
    {
      "owner": "Document",
      "member": "extra_namespaces xmlns:w14 pair",
      "bytes": 61
    },
    {
      "owner": "Body",
      "member": "unchanged local q/x root record",
      "bytes": 120
    },
    {
      "owner": "Control",
      "member": "extra_attributes q/x namespace bag",
      "bytes": 90
    },
    {
      "owner": "Control",
      "member": "word_prefixes distinct context strings",
      "bytes": 204
    },
    {
      "owner": "Control",
      "member": "content_word_prefixes distinct context strings",
      "bytes": 204
    },
    {
      "owner": "Control",
      "member": "opaque RootSlot::Raw",
      "bytes": 11
    },
    {
      "owner": "selected original main OPC Arc",
      "member": "SharedRaw",
      "bytes": 409
    }
  ],
  "model_bytes": 690,
  "B": 1099,
  "multiplier": 124,
  "L": 136276,
  "one_complete_reader_invoice": 98,
  "reader_invoice_detail": {
    "q": 71,
    "x": 27,
    "reservation": "ONE aggregated98 reservation in raw_with_root_bindings_and_map_in before output allocation"
  },
  "N": 1389,
  "repeat_spent": 136122,
  "remaining_before_primary": 154,
  "primary_invoices": [
    {
      "producer": "first writer_bytes_match actual Body frame",
      "q": 71,
      "x": 27,
      "total": 98
    }
  ],
  "remaining_after_primary": 56,
  "fresh_reference_invoice": 98,
  "fresh_reference_outcome": "aggregate98 fails with56 remaining, no new namespace debit, sticky refusal",
  "final_spent_on_proposed_successful_primary_then_failed_reference": 136220,
  "primary_cache_qualification": "actual opening canonical record, explicit CT_Document extra namespace w14, complete frame equality, actual staged table by-value and no Field words, expected full writer bytes",
  "forbidden_profile_changes": "No retuning, budget setter, generated reseed, parser/writer/cache eligibility or API change",
  "runtime_qualification": "Every factory, model, cache, B classification, full read, primary and fresh reference premise must actually qualify before runtime/RED/GREEN credit"
}
```


## Q1792 adopted ancestor-aware inherited item writer, 2026-12-01

Root adopts the complete bounded companion, caller inventory and discriminator obligations below after genuinely independent changed-contract pass 1 reports zero defects, zero smells and zero nitpicks. This adds exactly one visible doc-hidden Rust method to API8 and preserves all old signatures and contracts. Existing approved FieldStories and layout work may use it after current-source rebind and implementing owner acknowledgment. No implementation, runtime, provider or full feature acceptance is supplied by adoption. Preserve the entire earlier734790-byte contract, including distinct C9b and all original immutable profiles.

# F405 Q1792 ancestor-aware inherited item writer proposal

Normal DESIGN AUTHOR amendment, unadopted and unimplemented. This is a bounded proposed appendix for the existing sole F405 plan, not a second plan or independent review. Only this scratch folder changes. No canonical plan, progress, source, HLD, status, controller, target or runtime action is authorized. Different independent assessment and separate Root adoption precede source work.

## Governing contract and source gap

Current Root F405 is734790 bytes, SHA-25663d9c7af7a6d137244fb1c5f4578a0c3d4f757ba31cdf10bcbabe1047e112d5c. Its exact earlier712936-byte bc3cb528 prefix and complete adopted C9b suffix remain. Approved whole-contract/API8 factory, context, old-result, same-parent, storage and finalizer laws remain normative. Q1792 adds one missing public callable seam. It does not modify any C9/C9b/C10b/profile/evidence.

N denotes immutable Source25 Native document603b849b. L denotes Source24 lower documentfd0096a6. F denotes Source14 Native field8c9b0c87. T denotes their exact Source18 lower text246cae7a. Full hashes are in PINS.json and source excerpts retain original path/lines. f401 is actively writing later Native document/field/layout. Those moving images are not used as frozen authority. After adoption its actual owner acknowledges this revision and re-censuses its current Base before source continuation or freeze.

L:16685 body_item_xml_with_ancestor_declarations accepts the actual item and borrowed ordered ancestor frames, then calls the existing substantive write_body_item_in with work=None and capture=None. L:16675 body_item_xml_with_body_work accepts a parent but fixes ancestors to []. F:4746 updated_main_field_source requires the actual writer-time ancestors from canonical physical paragraph starts at F:4713. Neither existing entry expresses both operands. Dropping frames or invoking ordinary None from that continuing FieldStories path violates the inherited-parent contract. This is a real consumer callable gap.

## One exact additive public method

In existing rdocx_oxml::document::CT_Document select:

```rust
#[doc(hidden)]
pub fn body_item_xml_with_ancestor_declarations_and_body_work(
    &self,
    item: &BodyContent,
    ancestors: &[&[(String, String)]],
    capture: &ParseCaptureWork<'_>,
) -> Result<Vec<u8>>;
```

These are the existing concrete lower types and OxmlError Result. Parent is mandatory, not Option. No public generic, Source parameter, amount, error type, callback, factory, token, module or crate is added. The owned Vec borrows neither self/item/frames nor parent. No new explicit lifetime or auto-trait promise is selected.

The entry owns one Writer<Vec<u8>>, calls existing write_body_item_in(item, ancestors, &mut writer, None, Some(capture)) ONCE, then returns that writer's actual owned bytes after success. An actual core Err escapes unchanged with no Vec. This is a real output-producing entry with its destination writer, not a forwarding-only debit or numerical hook. The substantive algorithm remains in the existing private core. No second writer/parser, wrapper XML, reconstructed Body, new model clone, duplicate reserve or after-success serialization is introduced.

Keep the existing ordinary body_item_xml, body_item_xml_with_ancestor_declarations and inherited body_item_xml_with_body_work signatures and bodies. Their ordinary []/None, actual ancestors/None and []/Some policies remain exact respectively. Do not force ordinary callers to acquire an owner or turn them into additional wrappers. The existing private writer generic is unchanged, with no new type/module/trait/file.

## Core order, role and ownership

Preserve the existing core at L:16705 onward. First census actual borrowed ancestor binding work/scope, actual current root declarations and retained paragraph-source work, then the existing one source-envelope check/arithmetic and item model admission. These are old source/frame Results and the old retained-source envelope, not Body capacity. No new early parent check moves ahead of those reached old causes.

Keep the actual root binding scope and current Body record read. The synthetic Body start at L:16763 stays Publication scope preparation with the actual parent snapshot Some, emission=None and capture=None. It is not emitted output and not a namespace invoice. Then install actual Body scope and ancestors outer-to-inner, retain current destination and decoded original declaration overlay, and place the SAME mandatory parent only in the existing BodyPublicationContext capture. This is the existing [] work companion policy with the real ancestor operand restored, not an extra charge or new accounting algorithm.

Actual local declarations win over inherited frames under the same current planner. Empty ancestor list, empty frames, default/undeclaration, aliases, duplicate equivalent layers and shadowed x/w keep the accepted existing domain. No stricter validator is added. Callers prove current writer-time frames. This method has no Source/path operand and cannot independently prove Source currency or invent a membership error from frame strings.

The paragraph-local foreign-w branch at L:16776 remains the actual Source path using the real borrowed original root/Body/ancestor declarations. Other Paragraph/Table/Control/RawXml variants retain the existing write_body_content Publication/opaque behavior. Finalizer-added emitted w14 never becomes earlier original context. No role, absolute range, map, reference recipe or unknown XML changes. Existing item need-not-be-direct-Body-member behavior remains, without a new membership refusal.

The same inherited parent continues through actual PropertyReplayContext and every reached selected descendant. Existing Field WordOperationWork is separate. Every actual new namespace output pays before its selected allocation/push, including an intermediate later discarded. Repeated writes pay repeatedly. Failure retains successful spent prefix, does not debit a failed reservation, and stays sticky. Ancestor/source-envelope work is not additional MODEL raw input. No refund, input reset, per-frame/paragraph/Field account or grant is introduced.

The new entry neither acquires nor finishes its parent. Actual successful output returns locally under that continuing owner, while the real enclosing root retains ownership through its existing output/install acceptance. Real escaping old errors keep exact payloads, order and partial effects and are never replaced by a success finalizer. A genuinely earlier old source/model/ancestor error wins where reached. No unvisited later old error is promised priority over actual new selected-output refusal. Existing guards restore reverse scope order on Ok, Err and unwind. Account result retains no model/frame borrow.

No retry through ordinary None, bytes fallback, callback/message classification, conversion into Field normalized-work cause or swallowed error is selected. Existing optional catches may retain their old choice, but a swallowed Body refusal remains sticky in that SAME owner and prevents otherwise-successful outer acceptance. No compatibility validator finish followed by a new continuing owner is allowed.

## All frozen actual callers

CALLERS.json enumerates seven calls plus the declaration. Frozen Source21's selected transport census omitted the ancestor method. The ordinary integrated crates search confirms these same owner families at its own older line epoch, not current moving worker identity. Actual current-Base/cfg/constructor and signature re-census remains mandatory before source freeze.

| Frozen call | Disposition |
| --- | --- |
| F:4746 updated_main_field_source, declaration F:4638 | Production continuing FieldStories uses the NEW companion with same item, exact actual ancestors and inherited parent |
| N:96141 fx272_public_page_cache_update_preserves_ancestor_namespace_context::run_case | Keep existing ordinary None coordinate oracle, literal matrix and every result/custody assertion. Add genuine Some companion and actual public field-update coverage, never test-only fake production migration |
| L:16671 CT_Document::body_item_xml | Unchanged ordinary adapter using existing [] ancestor method and None, no new owner |
| L:31456 scoped_template_word_nested_ordered_request_requires_actual_reparse_facts | Keep ordinary expected-byte oracle and real existing Source/Field/map assertions. Add separate inherited parity, without altering constructors or Source roles |
| L:31751 scoped_template_word_parsed_changed_cache_maps_survive_publication | Keep ordinary expected output and real consuming source/map flow, with additional inherited parity only |
| T:47739 existing emitted/original namespace producer control | Keep ordinary finalizer-added-w14 and ruby/context assertions, add genuine inherited parity at original writer frame |
| T:47952 ancestor_frame_work_is_admitted_with_one_shared_envelope | Keep ordinary long-frame envelope test, add inherited equivalent from actual held input. Unused long namespace text is not positive output demand |

FieldStories production migration remains the separate active implementation block. updated_main_field_source uses its already selected private inherited-parent transport under its actual independent root. Keep the old mandatory resource/validation frontier and retain the genuine owned parent returned from substantive validation-in. Public evaluate/update/update-all/layout-backed/REF/TOC shapes and their old root acceptance/partial-effect policy remain. Q1792 adds no Native root, constructor or scope discriminator.

Within that method retain the one current canonical writer, restored-source boundary/inverse maps, source paragraph inventory, actual certified roots and checked physical paths. story_namespace_ancestors_at receives the SAME canonical starts and its real frame indices supply the SAME outer-to-inner ancestors. Keep checked first/last bounds, paragraph admission and missing-ancestor error before output. Pass those exact operands to the new companion.

Keep the already existing BodyContent::Paragraph(Box::new(paragraph.clone())) temporary at its original evaluation point. It is an old writer temporary, not a new clone for acquisition or new input funding. No extra clone, wrapper, regenerated root or frame substitution is added. Preserve emitted-buffer observation, exact canonical[first..last] equality, same_field_inventory, update cursor/replacement maps and current-source install. Do not change coordinates or invert regenerated output to hide a mismatch. Stale/missing paths or wrong frames retain their real earlier error or existing proved-path mismatch. Lower receives no artificial Source to validate.

Any actual owner/model/package/frame replacement retires correspondence according to its existing Native law and re-enters the real current writer proof where required. Equal bytes, old paragraph ordinal, related part name or a previous true comparison cannot recover stale lineage. The numeric companion supplies neither currentness nor new Source authority. Active f401 acknowledges adopted plan and actual caller/lifetime/cfg implications before continuing.

## Required discriminating controls in existing carriers

Preserve all old tests/literals. Use current Native/lower unit modules and existing integration banks, with no new test file/module/binary or helper framework.

| Control | Concrete input and assertion |
| --- | --- |
| Nonempty physical ancestors | Existing fx272 paragraph/table/cell owner, global/shadow/duplicate-frame cases. Actual canonical slice, current path and real collected frames. Some and ordinary outputs equal that exact slice. A genuine differing case must reject [] or wrong-frame substitution, not just compare two equally wrong outputs |
| Foreign w and alias | Actual paragraph-local foreign-w/Word alias and opaque QName-valued/root/child payloads from existing tests. Retain exact Source-role output and errors. Keep finalizer-added-w14 exclusion and original ruby/source context |
| Empty ancestors and None | New companion [] on SAME item/frame and healthy genuine parent equals current body_item_xml_with_body_work. Old ancestor method [] stays ordinary. Empty individual frames and duplicate equivalent layers retain prior overlay/order and zero additional declaration output where unused |
| Body root states | None, Some(empty record), declaration-only and semantic attributes under actual parent snapshot. Distinguish absent record from absent parent. Synthetic Body scope stays uncharged. Item-local binding overrides inherited ancestor, including default/foreign/alias |
| Actual item variants | Paragraph/Table/Control/RawXml retain their existing variant bytes/error counterpart, selected maps/roles and old resource semantics. No ignored item variant or new general serializer fallback |
| Currentness/source errors | Actual Native missing ancestor path, stale physical owner, escaped certified interval and post-emission source mismatch retain old errors and no installation. Lower signature promises no Source identity check it cannot perform |
| Positive actual invoice | Real parsed held paragraph with canonical w, retained local xmlns:x=urn:inner and x:flag=keep under actual ancestor x=urn:outer. Establish actual retained root record and emitted local x declaration. Its real namespace syntax is7+4+9 =20. Canonical w is omitted by the existing planner. Verify actual producer and old output independently, never infer work from whole output size |
| Repeated same parent and refusal | One actual input acquisition, repeated actual positive companion, successful paid prefix then sticky refusal with no returned partial Vec and no failed debit. Actual current model slots are enumerated independently before fixing a finite count exceeding their bound. No setter, fabricated state, generated reseed, copied input frame or renewed parent |
| Old error and restoration | Genuine existing representable invalid item/root-record/ancestor-envelope constructors, clear and already refused parents. Assert exact earlier old Result where reached before the first Body gate. Preserve later/unvisited branches as unqualified. After actual failure or caught unwind, independent ordinary scope sees original namespace state/bytes |
| Lifetime/root finalizer | Scheduling borrows end before mutation. Returned Vec survives local frame/parent drop and stores no borrow. No local acquisition/finish. Actual update/evaluate/layout roots retain same owner through final output/install. Caught optional refusal blocks later success, escaping old error retains old cause/effects |

The positive20-byte invoice is prospective source-derived fixture material, not new allowance or runtime evidence. T:1937 reserves actual emitted namespace syntax. The full held forest for the concrete input must be independently enumerated from actual retained raw/context/member storage BEFORE authoring its fixed finite repeat count. No output-derived count or after-failure retuning qualifies. Use existing private owning-module acquisition/observations on actual document and detached item references, without clone/wrapper solely for capacity and without exporting dependency cfg(test) counters. Actual same owner supplied twice still deduplicates, separately owned equal storage does not. Ancestors are context operands and do not become extra selected MODEL input merely because passed here.

The old long-frame test has unused x and can produce zero positive namespace demand. It proves its retained envelope/context law and cannot replace the required positive-output/refusal control. A setup-only pass or swallowed error does not qualify that control. Where no genuine old error/poison/overflow input is available, keep it explicitly unqualified rather than fabricate a giant slice, field/state assignment or arbitrary callback error. All reached errors use actual original causes.

Native controls compare actual ordinary/inherited values, field instructions/cache/properties/references, counts/callback order where reached, original package/model/held state and required save/reopen. A test must reach the real new call and existing public update path, not merely compile its signature. Keep source/capture proof, publisher and finalizer observations separate. Missing supported premise reopens normal design/source work. Characterization plus genuine missing-parent sensitivity may be appropriate for an additive API. Compiler/setup failure is not semantic RED.

## HLD, public API8 and compatibility

Add exactly one row to the operative API8/current public-method inventory using the signature above. Preserve all existing rows, factories, public Body-field break, selected [] work companion, Q1777 actual namespace attribute push API and adopted C9b. This new doc-hidden method is still additive public Rust surface. Existing public source signatures, literals, binding APIs, dependency direction and layout inputs remain unchanged by this method. Include its symbol in API docs, installed/WASM/packaging applicability and final three-host SemVer/F321 union. No version or publication action is selected.

Use the existing required HLD03/04/10/12/14 file set. Reconcile03 lower writer ownership/actual inherited entry,04 physical writer-time namespace frames and no Source authority,10 exact lower public signature and unchanged Native/Python consumers,12 ordinary/inherited/old-error/prefix/caller sensitivities, and14 this concrete FieldStories closure. No new HLD file or competing accounting policy. These are implementation work before freeze/verification, not completed by the packet.

## Remaining work and end

No source lease/compiler lane/runtime/controller follows. After different assessment and adoption, actual source owner acknowledges current revisions, rebinds receivers/cfg/callers and performs ordinary implementation, borrow/type/lifetime checks, genuine tests/sensitivities, independent microscope to0D/0S/0N and scoped checks. Newly incompatible current callers are normal registered findings, never implicit API expansion.

Complete FieldStories roots/descendants/update/evaluate/layout/REF/TOC,75+14/C12, all actual C9b premises/execution, C11 near-limit/related/live-install, detached/deep/setter/property/boundary/section/raw/layout/Table/HTML/Markdown, work/storage/error proofs, HLD/API/compatibility,21-selector/four-configuration LOCAL, full working microscope, provider integration/ancestry and final Native/Python/Word/schema/hash49/resource/CI/SemVer/F321/sprint union remain. No full source, provider or status credit follows from this proposed endpoint. END normal author.


### Adopted complete frozen ancestor-item caller inventory

This inventory identifies its actual frozen source epoch. Current authoring must rebind the same operation and operands without treating old line positions as current evidence.

```json
{
  "actual_frozen_matches": [
    {
      "path": ".claude/scratch/F-X405-Q1787-source25-20261201/after/crates/rdocx/src/document.rs",
      "line": 96141,
      "kind": "call",
      "text": ".body_item_xml_with_ancestor_declarations("
    },
    {
      "path": ".claude/scratch/F-X405-Q1784-source24-20261201/after/crates/rdocx-oxml/src/document.rs",
      "line": 16671,
      "kind": "call",
      "text": "self.body_item_xml_with_ancestor_declarations(item, &[])"
    },
    {
      "path": ".claude/scratch/F-X405-Q1784-source24-20261201/after/crates/rdocx-oxml/src/document.rs",
      "line": 16685,
      "kind": "declaration",
      "text": "pub fn body_item_xml_with_ancestor_declarations("
    },
    {
      "path": ".claude/scratch/F-X405-Q1784-source24-20261201/after/crates/rdocx-oxml/src/document.rs",
      "line": 31456,
      "kind": "call",
      "text": ".body_item_xml_with_ancestor_declarations(&item, &[])"
    },
    {
      "path": ".claude/scratch/F-X405-Q1784-source24-20261201/after/crates/rdocx-oxml/src/document.rs",
      "line": 31751,
      "kind": "call",
      "text": ".body_item_xml_with_ancestor_declarations(&item, &[])"
    },
    {
      "path": ".claude/scratch/F-X405-implementation-checkpoint14-20261201/after/crates/rdocx/src/field.rs",
      "line": 4746,
      "kind": "call",
      "text": "let emitted = self.document.body_item_xml_with_ancestor_declarations("
    },
    {
      "path": ".claude/scratch/F-X405-implementation-checkpoint18-20261201/after/crates/rdocx-oxml/src/text.rs",
      "line": 47739,
      "kind": "call",
      "text": ".body_item_xml_with_ancestor_declarations("
    },
    {
      "path": ".claude/scratch/F-X405-implementation-checkpoint18-20261201/after/crates/rdocx-oxml/src/text.rs",
      "line": 47952,
      "kind": "call",
      "text": ".body_item_xml_with_ancestor_declarations("
    }
  ],
  "calls": 7,
  "declarations": 1,
  "new_public": "CT_Document::body_item_xml_with_ancestor_declarations_and_body_work(&self, item: &BodyContent, ancestors: &[&[(String, String)]], capture: &ParseCaptureWork<'_>) -> Result<Vec<u8>>",
  "integrated_search_scope": "ordinary crates confirms same owner families at an older integrated epoch",
  "current_Base_rebind_required": true
}
```


## Q-S961-INT-1798, Root adopted contract extension

Root adopts the complete bounded proposal below under the standing S96.1 ruling after genuine independent contract review `.claude/reviews/F-X405-Q1798-layout-consumers-contract-pass-1.md`. The review reports 0 defects, 0 smells and 0 nitpicks. Report SHA-256 `dea39c1d604053541a922f32a82bbac23493de51745916cb3439afb716e191ca`. Packet manifest SHA-256 `1e8ef4929f114ff70b5067c47551a78c5d146c41f1d70170d2d0aae23b14fe8a`. The complete prior 756703-byte contract remains an exact prefix. This changes prospective implementation obligations only. Actual source, runtime, working microscope, provider, HLD and final acceptance remain due. The implementing owner must acknowledge this exact adopted revision before affected edits.

### Adopted complete PROPOSAL.md

# Q1798 existing layout consumer scope extension

Root normal design proposal for different independent review before adoption. Current F405 contract is756703B/bd9e319e. This closes actual existing private consumers revealed by Source27 CHECK1. It selects no public API, new file/module/type/trait/generic, input field, account factory or numeric rule. Source27 is moving author work, not a completed provider.

## Exact existing files and operations

Add crates/rdocx-layout/src/notes.rs to product context forwarding. Its existing pub(crate) NoteRegistry::build at119 currently takes LayoutInput as its first operand. Replace ONLY that private input operand with the already approved mandatory LayoutReadContext, keeping actual input and SAME work. Other operands, Result, algorithm, stream/width/numbering selection and existing note_body_context restoration remain. Engine's existing substantive note build call receives its actual original or prepared-view context, with the SAME parent. No independently acquired note root.

The actual note Paragraph call225 and Table call245 must pass that context to the already changed private inherited layout producers. Derived note views reborrow against the same parent. Existing SourceRegistry/story/path/id and font/media/numbering operands remain separate and unchanged. Every actual selected note reader/writer, note/reference projection and table descendant uses that continuing work. Do not call ordinary public layout facades to make types match, infer work from Source ids or renew from derived note models.

The registry remains owned data with no stored operation/work/lifetime. No new LayoutInput or Engine account field, NoteRegistry field or public method is added. Parent final result/cache/media acceptance remains with the existing approved true layout root. Preserve old reached errors, partial effects and restoration before otherwise-successful root refusal.

The three existing notes tests calling build at612/628/649 get genuine original-input for_layout7 owners at their independent test boundary and a mandatory concrete context. Complete the actual owner before successful test acceptance. Old failure assertions remain their exact old cause, not replaced by a success finalizer. No fake scope, Source, capacity or discarded Error.

Add crates/rdocx-layout/src/paginator.rs for TEST-ONLY caller migration. The two current private paragraph-hook uses at11697 and12085 must get genuine original LayoutInput/actual detached Paragraph owners using approved for_layout7 and pass the concrete context. Preserve all literals, source-id operands, deterministic FontManager, original model, layout results and every geometry/pagination assertion. Reuse actual held references without clone/wrapper for acquisition. No paginator production change or page policy is selected.

## Evidence and acceptance

CHECK1 actually reached10lib/45libtest diagnostics, including these existing consumers, on the pinned toolchain with offline locked jobs2. Author reports actualwait101 with qualified source guards and manifestd1794601a098fce95d1ce24a85b18629d93c67ef211685a1ea2af6348cab7bee. This proposal uses exact frozen before images of notes and paginator, not an implementation claim for moving engine code. Existing actual NoteRegistry caller and two private layout operations require the selected same-context contract regardless of later line movement. Re-census actual names/cfg/callers before source freeze.

Preserve ordinary standalone public layout roots and all approved inherited hooks. No Some-to-None, input-derived work inference, synthetic document, new allowance, global error classifier or extra reader. Verify ordinary/inherited healthy equality and old error/restore behavior through existing genuine note/paginator controls and scope-appropriate checks. A successful compile is type evidence only. Complete note/source/cache/root and all F40521-selector/four-configuration/working/scoped/final duties remain.

This extends the operative implementation FILE list and private caller closure only. Public API8 signatures, seven-operand for_layout and the existing HLD03/04/10/12/14 work list remain exact. input.rs remains read-only. The source owner must acknowledge adopted revision and include both files in source/mode/caller/work/preservation evidence. Different independent review and Root adoption precede file edits. No compiler or source action is granted here.



## Q-S961-INT-1799, Root adopted complete callable extension

Root adopts the complete bounded proposal and census following independent contract review `.claude/reviews/F-X405-Q1799-field-source-replacements-contract-pass-1.md` with 0 defects, 0 smells and 0 nitpicks. Review SHA-256 `f8999a4be58d631816abbee0752236bdcab44a2dcd0f312fdbaed23125a72a77`. Packet manifest `e37ce6a8c1dd8cdfa91f948a3dd79fdf227330ce3d977fe95bb00d9974b42002`. The complete previous761960-byte plan remains an exact prefix. This adds the selected existing lower text.rs endpoint and actual Native caller obligations, not implementation, runtime, provider or completion evidence. The implementing owner must acknowledge this exact revision before affected edits.

### Complete adopted Q1799 proposal

# F405 Q1799 inherited paragraph Field source replacement closure

Normal design-author proposal for different independent review and separate Root adoption. This packet writes only its new scratch folder. It is not implementation, a second tracked plan or independent review. No canonical/source/progress/status/HLD, Cargo, runtime, target, controller or grant is changed.

## Current governing source and gap

Current Root F405 is761960 bytes, SHA-256475d422d217335c90f6064b6dfa1314e2c1478bcd0b5829c159f22292b37fd93. The preceding756703-byte bd9e319e image and Root's appended Q1798 layout scope selection remain exact. Source27's earlier bd9 acknowledgment is a historical source epoch, not authority to ignore later adopted changes. Q1799 supplies one new proposed public lower companion and its actual caller closure, without changing the approved Body/Field work law, API8 baseline, Q1792 or Q1798 scope.

Read both Source26/Source27 HANDOVER files. Both frozen packet manifests authenticated completely. They are partial implementation checkpoints, not currently callable-complete or semantically qualified. Moving author trees are NOT treated as immutable source. PINS.json binds Source26 Native documentd7d2/fieldd17c, Source27 Native document/field13997 and unchanged Source18 lower text246cae7a. C is its exact Source15 control source. COMP is frozen F387Source53 comparison for ordinary call inventory only, not imported into F405 or recertified. No moving Source28 or F387 source is used.

The exact lower API at T:24246 field_source_replacements_at(&self,run_idx,output) creates WordOperationWork::model_fields, then selects body None in its crate-private _in core. Native staged_paragraph_field_source_replacements already receives the real mandatory parent at F27:27312 but calls that old public API at27338. Its existing parent is therefore lost at this boundary. The private _in method is inaccessible across crates. Neither an ordinary None call nor making the private core public supplies the selected minimal contract.

## One exact additive public endpoint

In existing rdocx_oxml::text::CT_P select:

```rust
#[doc(hidden)]
pub fn field_source_replacements_at_with_body_work(
    &self,
    run_idx: usize,
    output: &mut Vec<(Vec<u8>, Vec<u8>)>,
    capture: &crate::document::ParseCaptureWork<'_>,
) -> Result<usize>;
```

Result is the existing OxmlError result. The output is the SAME caller-owned append vector. Return is the existing physical run-coverage count. No public generic, callback, new type/module/file/trait, Source parameter, work setter, operation registry or numerical argument is added. Parent is mandatory, not Option. No new borrow survives in output or return.

The new endpoint performs exactly the same old WordOperationWork::model_fields(self.writer_field_roots()) construction FIRST, retaining its actual errors and work. It then calls the SAME field_source_replacements_at_in(run_idx, output, (&mut work, Some(capture))) exactly once. There is no second field walk, writer, parser, output vector, Source replacement or retry to manufacture the outcome. This is a substantive public append operation using one real private implementation, not a numeric debit hook. The legacy public method remains byte/signature-compatible and retains (&mut work,None). Private _in remains crate-private with its actual existing state operands. No duplicated algorithm or new forwarding facade is selected.

No capture check, independent acquisition or parent finish is inserted before model_fields. The old initial Field model guard may fail even for a requested run with no selected Field, because it retains the old writer_field_roots domain. That earlier Result must still win over a sticky Body parent. Do not optimize it away, create a reusable Field budget or merge Word work into Body state.

## Exact core and mutation law

T:24255 already obtains a local owned Body account ONLY when state.body_work is None. The new Some entry does not take that branch. It reaches the same actual admit_namespace(0) before field_span_at or content dispatch. Old None still acquires the actual paragraph input through the existing owning helper and finishes its successful local result. New Some neither acquires nor finishes. Descendants receive the SAME supplied parent, with no per-Field/span/run renewal.

For an actual shared physical field span, preserve field_span_at, unchanged raw-copy versus detached_field_span_in choice, exact actual source bytes and complete physical coverage. An untouched span retains its real raw.to_vec path. A changed span retains one actual detached writer and every current source/context/Field guard. The existing admit_namespace(0) remains immediately before output.push. Return exactly end-run_idx, including physical shared runs, so Native next_run skips exactly the existing complete group. No new source selection, span split, coverage approximation, map, reparse or borrowed result is introduced.

Otherwise preserve iteration through the requested actual run's content in order. Each real Field calls source_replacement_in with the existing Word work and SAME Some parent once. A non-Parsed Field's actual None still maps to OxmlError::MissingElement("the source of a parsed field") at the paragraph boundary, not an empty source or skipped Field. A valid absent/out-of-range run or non-Field run retains the old success count1 and no new pair, after old Word construction and the actual Body entry gate. A sticky parent must refuse before that otherwise-successful no-output return. Do not relabel real no-field/no-source cases as each other.

Existing output entries are retained. Successful pairs append in the original order. The operation is NOT transactional over the entire output vector: if one earlier Field appends and a later Field fails, the earlier pair and reached work remain. Do not clear, roll back, stage an alternate vector or replace partial success with an invented all-or-nothing contract. For a shared span the push occurs only after its complete replacement succeeds. Refusal before that push adds no pair, while successful earlier output remains. Failed namespace reservation retains the successful spent prefix and does not debit its failed invoice. No refund or regenerated input is introduced.

Actual source_replacement_in at T:8920 keeps Parsed-versus-New disposition and its old writer/context roles. detached_field_span_in at T:24303 keeps original source scope, actual source owner selection and Field normalization. Scope guards and owned temporaries retain original drop/unwind order. The new companion mutates only caller output through the already existing append operation and numerical parent through its actual selected producers. It does not mutate the paragraph, Field identity or Source roles. Self/output borrows are synchronous, and output owns all Vec bytes.

On a reached old Err, return that exact Err and preserve reached partial effects. No new success finish replaces it. A swallowed Body error remains sticky in the real enclosing owner and blocks otherwise-successful outer acceptance. Native/Field/callback errors sharing a message remain their actual classes. There is no later status/message inference, byte fallback or Some-to-None retry. On success the caller retains its continuing root through actual existing publish/install/finalizer, and this private append utility is not a new root or final acceptance frontier.

## Complete bounded caller inventory

CALLERS.json records exact method matches and Native parent routes in frozen images. Ordinary integrated source search confirms the same actual owner families at a separate read-time epoch. Current Base/cfg/caller identity still requires acknowledgment and re-census before source freeze. A changed caller is a normal finding, not an implicit new API or discarded parent.

| Frozen actual consumer | Selected disposition |
| --- | --- |
| F27:27338 staged_paragraph_field_source_replacements, declaration27312 | The ONE Native inherited public call migrates to the new companion with boundary, same &mut replacements and its existing body_work |
| F27:1716 shape_textbox_paragraph_groups and27122 patch_legacy_story_field_sources | Keep actual inherited parent through the same Native helper, no new account/extra source walk |
| F27:27298 and27299 paragraph_field_source_replacements | Keep original-before-staged order, same actual parent and exact cardinality/source pairing/error behavior. Do not infer identity from equal copied bytes |
| F27:27329 recursive admitted revision and27359/27370 control revision/paragraph routes | Keep actual accepted-owner order and same parent through recursive helper calls. No public facade is inserted into recursion |
| T:24252 legacy public adapter | Remains None and preserves exact old model_fields construction/signature |
| T:27251 existing private paragraph cache edit producer | Retains its real passed Word work and optional/same Body parent through _in. It does not call the new public entry and construct a second Word work |
| C:1531 existing inline legacy form span producer | Retains direct private core call with existing Word work and Some(capture), exact span/cardinality/error checks. No new public call or parent reset |
| T:42569 fx405_source_detached_and_span_share_real_parent_refusal | Keep current direct private producer test and sentinel/no-append assertions. Add public-companion exercise rather than replacing private-core coverage |
| COMP:23375 paragraph model/copy association,34334 whole_run_groups,43715 detach_field_spans,45661 modeled_paragraph_run_spans and53809 existing qualify test helper | All FIVE ordinary comparison uses retain old field_source_replacements_at and its None semantics. Q1799 does not import a template/FieldStories account into comparison or change F387 publication policy |

The adjacent control.inline_field_source_replacements at C:1908 is a borrowed getter over actual pending edits, not a new parser/writer or missing inherited Field producer. Its borrowed values and Native copies retain their existing work accounting. Actual selected run Fields in append_control_field_source_replacements already call Field::source_replacement_with_body_work. Q1799 does not broaden that getter or infer Source authority from pending edit bytes.

No second Native implementation of the source replacement walk is selected. The helper still retains accepted controls/revisions, run boundaries, next_run, public source coverage and original output order. Existing FieldStories root creation, old validation frontier, staged candidate installation and actual layout/navigation descendants remain governed by the approved contract. No signature change to public Native/Python methods or new root is introduced. After adoption the active source owner acknowledges this plan against its latest actual code, including Q1798 and any later Root changes.

## Discriminating tests in existing carriers

All old tests and literal/profile values remain. Use existing lower text::tests and Native field/document test modules. No new test binary/file/module, private controller, registry injection or quota hook.

| Control | Genuine operands and required assertion |
| --- | --- |
| Healthy public Some versus old None | Actual parsed simple and complex Fields, unchanged and modified cache, same source/context/input. Retain independent actual return coverage and appended ordered pairs, exact source/replacement bytes and preexisting sentinel vector. Finish real supplied parent clear. No is_ok-only value check |
| Shared physical span | Real existing begin/result/end group sharing a run with text and its actual span owner. Full old physical coverage, one actual group pair, exact untouched raw or modified detached output and next_run/canonical-source correspondence. Same-parent positive is not another created span |
| No Field/run versus no Source | Real empty/non-Field/out-of-range paragraph calls retain count1/no append on clear parent. Real valid Field::new has no Parsed source and retains MissingElement, not empty success. Repeat those actual cases with genuinely refused parent and preserve entry-gate ordering rather than fake flags |
| Existing real refusal | Reuse T:42551 actual parsed q:PAGE source/no-span setup and fx405_exhaust_field_parent_by_real_source_closure. The actual first closure must succeed with positive demand, finite existing bound reaches real refusal, new public entry then refuses with sentinel unchanged. Keep the old private test and its fresh independent healthy counterpart. No generated input or manual namespace-spent/limit assignment |
| Partial append and later old error | One genuine current Run containing a clone of an actually parsed no-span Field followed by a legitimate Field::new, not forged private Field/Source internals. Verify source getter prerequisites. The non-span loop appends the parsed pair, then the new Field's actual missing-source error leaves that first pair plus sentinel. A same-input old None counterpart fixes its exact coverage/error/output ordering. If actual model or grammar rejects setup earlier, preserve that first frontier and use an existing genuine multi-Field carrier rather than weaken expected partial effects |
| Earlier model_fields error priority | Use an existing representable old Field model/admission-error fixture through the actual ordinary constructors. Under clear and genuinely sticky parent, the new entry must retain the SAME earlier model_fields cause, before _in's Body gate. No fabricated OOM/huge-slice/error callback is evidence. If unavailable, that branch stays explicitly unqualified rather than a guessed RED |
| Error after paid prefix | Actual namespace-producing parsed source with old writer/retained context, successful earlier pair/copy and a later real refusal. Observe existing successful spent prefix, no failed debit, retained output and sticky owner. Do not give each Field or span another account |
| Native current-source lifecycle | Genuine staged main/related/control/revision/textbox parent routes and original-before-staged helper. Verify no local acquisition, same parent through real Source pairs, exact old source errors/cardinality, actual install/reopen/held-state results and old errors on late failure. A private core call alone cannot qualify this public caller gap |
| Lifetimes/old optional paths | Account stores only numbers. Temporary source/replacement Vecs and completed pair output borrow no parent. Preserve scope restoration and all earlier/later old side effects. A real old catch can swallow its actual error, but same-parent sticky refusal prevents final success without renewal |

The additive API itself does not require inventing an old semantic failure. Real characterization plus a sensitivity that replaces the Native new call with the old None route can discriminate parent loss using the actually refused parent, after genuine setup. Source/static checks and compiler failures are not semantic RED or mutant kills. Profile constants may not be tuned to obtain the desired result. No runtime occurred in this proposal.

## HLD, API8 and compatibility

Add exactly one row for CT_P::field_source_replacements_at_with_body_work to the operative API8/current public lower writer/append inventory, with the full signature above. The old public signature and ordinary comparison callers stay exact. doc(hidden) is still public additive Rust surface. No struct field, Source type, public input, Native/Python/WASM/CLI entrypoint or generic changes. Include this symbol and old compatibility in API docs, installed/package/WASM and final three-host SemVer/F321 union, without choosing a version, tag or publication now.

Use the existing F405 HLD03/04/10/12/14 list. Document lower ownership and one existing substantive append core in03, real source/context/group/partial-append and no new Source authority in04, exact public companion/ordinary signature in10, genuine Some/None/old-error/prefix/span/caller controls in12, and actual inherited consumer closure in14. No new HLD file or competing budget policy. Pending HLD preparation must treat this new approved-but-not-yet-implemented endpoint as ineligible for current-availability prose until coherent actual source and callers qualify.

## Remaining gates and end

This packet supplies no source/runtime lease. Independent different-agent contract review precedes Root adoption. Actual author then acknowledges current canonical revisions, implements only selected source/callers, seals coherent source/cfg/work/old-test preservation and runs separately granted appropriate checks. A new incompatible current caller or unrepresentable mandatory positive reopens normal source/design work.

All full FieldStories/notes/paginator/layout root and descendant migration, Q1792 controls,75+14/C12, C9b fixed profile qualification, remaining C11 related/live-install/near-limit, work/storage/error/lifetime proofs, HLD/API/SemVer,21-selector/four-configuration LOCAL, full working microscope, provider integration/ancestry and final Native/Python/Word/schema/hash49/resource/CI/F321/sprint union remain due. Frozen Source26/27 partial checks and actual failure history keep their own epochs. No provider/completion/status evidence is added. END normal author.


### Complete adopted Q1799 caller census

```json
{
  "method_matches": [
    {
      "path": ".claude/scratch/F-X405-implementation-checkpoint18-20261201/after/crates/rdocx-oxml/src/text.rs",
      "line": 24246,
      "kind": "declaration",
      "text": "pub fn field_source_replacements_at("
    },
    {
      "path": ".claude/scratch/F-X405-implementation-checkpoint18-20261201/after/crates/rdocx-oxml/src/text.rs",
      "line": 24252,
      "kind": "call",
      "text": "self.field_source_replacements_at_in(run_idx, output,(&mut work, None))"
    },
    {
      "path": ".claude/scratch/F-X405-implementation-checkpoint18-20261201/after/crates/rdocx-oxml/src/text.rs",
      "line": 24255,
      "kind": "declaration",
      "text": "pub(crate) fn field_source_replacements_at_in("
    },
    {
      "path": ".claude/scratch/F-X405-implementation-checkpoint18-20261201/after/crates/rdocx-oxml/src/text.rs",
      "line": 27251,
      "kind": "call",
      "text": "paragraph.field_source_replacements_at_in(boundary, &mut replacements,(&mut *work, body_work))?;"
    },
    {
      "path": ".claude/scratch/F-X405-implementation-checkpoint18-20261201/after/crates/rdocx-oxml/src/text.rs",
      "line": 42569,
      "kind": "call",
      "text": "assert!(paragraph.field_source_replacements_at_in(0, &mut output, (&mut word, Some(&parent))).is_err());"
    },
    {
      "path": ".claude/scratch/F-X405-implementation-checkpoint15-20261201/after/crates/rdocx-oxml/src/content_control.rs",
      "line": 1531,
      "kind": "call",
      "text": "let associated = paragraph.field_source_replacements_at_in("
    },
    {
      "path": ".claude/scratch/F-X405-Source27-FieldStories-layout-partial-20261201/after/crates/rdocx/src/field.rs",
      "line": 27338,
      "kind": "call",
      "text": "boundary + paragraph.field_source_replacements_at(boundary, &mut replacements)?;"
    },
    {
      "path": ".claude/scratch/F-X387-Q1793-source53-20261201/AFTER-comparison.rs",
      "line": 23375,
      "kind": "call",
      "text": "if paragraph.field_source_replacements_at(shared_index, &mut owners)? != coverage"
    },
    {
      "path": ".claude/scratch/F-X387-Q1793-source53-20261201/AFTER-comparison.rs",
      "line": 34334,
      "kind": "call",
      "text": "|| paragraph.field_source_replacements_at(logical, &mut replacements)? != coverage"
    },
    {
      "path": ".claude/scratch/F-X387-Q1793-source53-20261201/AFTER-comparison.rs",
      "line": 43715,
      "kind": "call",
      "text": "if paragraph.field_source_replacements_at(index, &mut owners)? != coverage"
    },
    {
      "path": ".claude/scratch/F-X387-Q1793-source53-20261201/AFTER-comparison.rs",
      "line": 45661,
      "kind": "call",
      "text": "paragraph.field_source_replacements_at(modeled_index, &mut sources)?;"
    },
    {
      "path": ".claude/scratch/F-X387-Q1793-source53-20261201/AFTER-comparison.rs",
      "line": 53809,
      "kind": "call",
      "text": ".field_source_replacements_at(0, &mut replacements)"
    }
  ],
  "Native_parent_routes_Source27": [
    {
      "line": 1716,
      "text": "groups.push(staged_paragraph_field_source_replacements(paragraph, body_work)?);"
    },
    {
      "line": 27122,
      "text": "staged_paragraph_field_source_replacements(&paragraph.paragraph, body_work)?"
    },
    {
      "line": 27298,
      "text": "let original = staged_paragraph_field_source_replacements(original, body_work)?;"
    },
    {
      "line": 27299,
      "text": "let staged = staged_paragraph_field_source_replacements(staged, body_work)?;"
    },
    {
      "line": 27312,
      "text": "fn staged_paragraph_field_source_replacements(paragraph: &CT_P, body_work: &ParseCaptureWork<'_>) -> Result<Vec<(Vec<u8>, Vec<u8>)>> {"
    },
    {
      "line": 27329,
      "text": "replacements.extend(staged_paragraph_field_source_replacements(content, body_work)?);"
    },
    {
      "line": 27359,
      "text": "output.extend(staged_paragraph_field_source_replacements(paragraph, body_work)?);"
    },
    {
      "line": 27370,
      "text": "output.extend(staged_paragraph_field_source_replacements(paragraph, body_work)?);"
    }
  ],
  "ordinary_comparison_public_calls": 5,
  "Native_inherited_public_call_to_migrate": 1,
  "private_existing_consumers_unchanged": "ordinary adapter, paragraph cache writer, inline control span writer, owning test",
  "current_Base_rebind_required": true,
  "ordinary_Root_crates_search": "same method owner families at read-time, not moving worker authority"
}
```


## Q-S961-INT-1800, Root adopted same-parent restart identity repair

Root adopts the concrete recommendation in the ended independent Source27 incremental review `.claude/reviews/F-X405-Source27-incremental-pass-1.md`, SHA-256 `f799797879acd82def7bae94df39690266b77cb93cb130294f6f26ddd07d9d96`. One defect, zero smells and zero nitpicks. This is remediation of the existing selected same-parent contract, not a new public API or account domain. That report uses the Source27 bd9 prefix as its contract epoch. Q1798 was separately adopted into475d before this appendix and remains authoritative. Its report wording awaiting adoption is historical, not an outstanding approval.

Carry the actual borrowed work through matches_memoized, memo identity, take_identity, compute and restart_body_identity into the existing inherited document serializer. Preserve paragraph/table admission, fingerprint and real owner-row short circuits, all memo states and byte identities, original Option catch and error priority. Keep the local None from an actual serializer error while sticky refusal remains visible to the actual enclosing finalizer. Store no account in Engine or persistent cache. Never acquire from the copied wrapper.

Close all four actual production families in frozen Source27 engine.rs5875/5896/5919/6931. Close test facade matches3748/use26077, for_content3802 before its first serializer, direct helper26519/26538, memo comparisons26151/26158/26343/26349/26354/26357/26370/26377 and note-owner26541. Standalone tests acquire from actual original content before the first producer and finish only otherwise-successful acceptance. Negative and retained-owner shortcuts still skip their old writer. Current source re-census remains required.

Add genuine directed control forcing actual memo identity serialization under the same original-input parent, separate from unchanged-owner shortcut. Preserve healthy byte equality, memo reuse and computation/storage controls. Prove cumulative namespace work and genuine refusal at that serializer and enclosing gate, without fake counters, tuned profiles, Source inference or a None retry. Frozen Source27 failed checks and review do not qualify this repair. A complete changed-source packet, genuine affected review, affected compilation/runtime, full working microscope, work/caller/HLD/LOCAL/provider/final gates remain due.


### Q1799 review documentary successor

The independent reviewer normalized one prose semicolon in its citation-alias paragraph after the staged prose gate. The report now hashes to `7f5b34b70213872e6f07155d3a0d727ea9e128bf7a70e9e37ecc4bcaf63e7fb8`. Verdict, mechanism, citations and adopted obligations are unchanged. The preceding adoption retains its original review identity as history. This paragraph supplies no implementation or execution claim.


## Q-S961-INT-1801 and Q-S961-INT-1803, Root adopted complete legacy setter contracts

Root adopts both complete bounded prospective contracts and caller censuses following genuine independent review `.claude/reviews/F-X405-legacy-setters-contract-pass-1.md`, SHA-256 `b882a920f60b26cb5922c25a1e3a83fcff6c2bcc2e5f0bd141c5fcbdadb19f25`, with 0 defects, 0 smells and 0 nitpicks for each and overall. The complete787459-byte21b2 contract remains an exact prefix. Corrected Q1801 direction2 preserves original direction1 as disclosed in its supersession record, closing documentary Q1805. This adds prospective callable/source/test/HLD/API obligations only, with no implementation, runtime, provider or completion credit. The implementing owner acknowledges this exact revision before affected source work. Source28 remains its frozen earlier source epoch.

### Complete adopted F-X405-Q1801-legacy-form-order-direction2-20261201

Packet manifest SHA-256 `2ea69c2d50e9ad4423f4eb84eb89b2bb960747956c9fb7f6e371d20a3ea0af82`.

# Q1801 prospective inherited source-order legacy Field setter

This is a bounded proposal for different independent contract review and Root adoption. It is not implementation authority, a second canonical plan, an approval, or execution evidence. Current F405 is the exact 787459-byte 21b2fa3e image in PINS.json. Preserve its entire prefix, A1-A12, T1-T12, all21 selectors/four configurations, whole LOCAL, fixed profiles, unfinished provider completion, INPUT, HLD and final riders. Source27 is a partial source epoch. Its already known unfinished ordinary-test caller migration does not establish compilation.

## Evidence and exact gap

Aliases T, C, F and N resolve to immutable full paths and hashes in PINS.json. SOURCE-EXCERPTS.txt carries numbered original lines. Frozen T8479-8485 ordinary public setter selects None Word and None Body parent. Frozen F2281-2287 already receives body_work but F2286 calls that ordinary public setter. This reacquires a local Field parent under a real inherited Native operation. It is the sole actual Native direct call to this public symbol in the frozen census. C3260-3267 and the three T8527/8541/8555 recursive calls already carry both channels and must remain private-core calls.

## Exact selected additional public callable

Add exactly this substantive doc-hidden public entry inside the existing Field implementation in existing crates/rdocx-oxml/src/text.rs.

```rust
#[doc(hidden)]
pub fn set_nth_legacy_form_value_in_source_order_with_body_work(
    &mut self,
    remaining: &mut usize,
    value: &LegacyFormFieldValue,
    parent: &crate::document::ParseCaptureWork<'_>,
) -> Result<bool> {
    self.set_nth_legacy_form_value_with_work(remaining, value, None, Some(parent))
}
```

This is the public boundary of the existing substantive source-order mutation, not a new numerical budget hook or generic forwarding abstraction. The operation performs real ordinal selection, mutation and publication through the one existing private recursive core. No new module, trait, generic, owner, Source role, quota or error variant is selected. Do not expose WordOperationWork or the private core. Do not duplicate its validation or recursive algorithm in the entry point. No Body admit, acquire, finish, reset, replay, receipt fabrication or extra validation occurs before the private call.

Keep the old T8479 signature and None,None delegation byte-exact. Its ordinary caller continues acquiring its own Field parent at T8495 after malformed validation. Do not change the old leaf set_legacy_form_value signature or ordinary semantics.

Change only F2286 to invoke the new sibling with remaining, &value and the already supplied body_work. Preserve map_err(Into::into), value ownership, call order, true/false control flow and same parent all the way from main/related Body traversal. No fresh root, parent clone, speculative fallback, second attempt or local finish belongs in Native. This amendment grants no new files beyond the existing text.rs and field.rs scope.

## Required semantics and precedence

T8494 validates malformed legacy owner before examining or acquiring any Body account. With a sticky inherited parent and malformed owner, the old malformed-owner error still wins. There is no new early parent status check. On parent Some the private core must not acquire or finish locally, including false returns. On parent None the existing owned account and finalization stay exact. The mandatory parent argument selects the inherited path but does not imply a new Source role, enrollment or eligibility assertion. Parent None at the outer approved context remains a real inherited model-work context, not permission to substitute this ordinary public method or acquire again.

T8499-8505 selects an owner legacy form first. Zero remaining calls the existing selected-leaf setter with the same parent. Otherwise remaining is decremented immediately. Subsequent malformed nested errors, raw-instruction suppression, no match or a late sticky refusal do not roll that decrement back. This amendment does not promise whole-operation counter or Field atomicity.

T8507-8559 preserves raw-versus-structured precedence exactly. A changed raw instruction with otherwise unchanged structure returns false after the possible current-owner decrement. Original nested_order applies only while structure is unchanged, followed by unvisited arguments and switches. Duplicate visits stay suppressed. Changed structure uses the actual current argument/switch order. No cached-result traversal, reparse, normalization, cached count shortcut or replacement order is added.

All nested calls retain work.as_deref_mut() and Some(capture). An inherited Word policy is not discarded or recreated. The public sibling intentionally selects None Word just like the existing public call. The selected leaf T9016-9063 first validates malformed owner, requires w:ffData, derives canonical display and only then obtains Word model work if absent. Preserve that order, wrong-value-kind errors, candidate clone point and two actual publication comparisons. A byte-identical no-op still performs the old parent gate. On mutation, parent refusal precedes the actual leaf install. This narrow existing leaf candidate behavior does not make earlier counter changes atomic.

T8562 result? preserves reached ordinary errors and actual performed work. Only an owned local account finishes. The final capture.admit_namespace(0) remains on successful true AND false paths, including raw-only short-circuit and no-match. It is not a namespace debit or an early gate. A sticky parent can turn an otherwise false result into error after counter effects. No new finalizer may mask an earlier malformed/type/publication error. Work already incurred is never refunded on error.

Borrow the caller's parent only for this call and its nested invocations. No parent, Word work, borrowed projection or scope escapes into Field storage or output. Returned bool carries no borrowed lifetime. Existing leaf cloning and original-instruction clone occur exactly where the private algorithm already places them. Do not add clone, replay or reset to make borrowing compile.

## Complete bounded caller disposition

CALLERS.json records every frozen occurrence of the affected setter and Native traversal family, including test-only occurrences.

| Caller | Required disposition |
|---|---|
| T8479-8485 ordinary public | Exact old signature and None,None core delegation |
| New public sibling | Same core once, None Word and Some existing mandatory parent |
| T8527, T8541, T8555 recursive calls | Preserve optional Word and same Some(capture), source order and early return |
| C3267 inline-control helper | Retain existing private core with Some(work),Some(capture). Do not route through the new public sibling and lose Word policy |
| F2286 actual Native inherited caller | New public sibling, same body_work and unchanged error conversion |
| F2271 immediate paragraph caller | Same parent and ordinal already threaded, no new account |
| F929,949,1642,2088,2160,2194,2224-2402 upstream bodies, tables, row/cell staging, controls and textboxes | Preserve actual selected model, related-story provenance, traversal order, candidate install and existing parent. New sibling does not qualify any upstream incomplete migration |
| F39184/39186/39188/39201/39367 existing ordinary test traversal hooks | Preserve test meaning. Their earlier partial-source missing parent operands remain original F405 caller migration debt, not permission for new production roots or a claim that this amendment compiled |

The separate F2366 ordinary inline-control setter loss is registered Q1803. It remains explicit and is not fixed by inventing a second API in Q1801. Read-only legacy_form_count_in_field and its old source-order mirror stay unchanged. Leaf set_legacy_form_value remains separate and ordinary. No other public setter call was found in the frozen selected files. Before source adoption the owner must rerun the same exact-symbol census against the coherent current source and reconcile additional real consumers normally.

## Discriminating source and eventual local tests

All tests below are prospective, uncompiled and unrun. Add modules to existing test entry points only. Existing public ordinary cases remain and their expectations may not be weakened.

| Case | Observable requirement and wrong repair rejected |
|---|---|
| Malformed selected owner plus sticky parent | Exact malformed-owner error before Body refusal, unchanged remaining. Reject early admit in new entry |
| Malformed nested owner after skipped valid owner | Exact nested malformed error and already-decremented remaining. Reject whole-call rollback or clone-and-install wrapper |
| Zero owners, no match and out-of-range ordinal | Real false, correct final remaining, successful late parent check. Under sticky parent actual Err with same preceding effects. Reject early false return |
| One selected text/check/dropdown form | Same actual Field bytes and selected canonical display/value as old ordinary setter under genuine healthy Some and genuine None owner contexts. No synthetic capture |
| Many nested owners with source order unlike storage | Correct current owner, argument, switch and nested selection, each once. Reject structural-order simplification or double visits |
| Raw-only override with unchanged structure | Current owner decrement retained, descendants suppressed, actual false and late sticky refusal as applicable |
| Changed structured instruction | Current structure fallback order applies, old stale nested_order does not select an obsolete owner |
| Wrong value kind plus sticky parent | Reached old type/display error wins at the selected leaf, preserving remaining and preexisting mutation state. Reject frontloaded Body check |
| Actual publication failure after earlier work | Exact old error and incurred prefix retained, no finish overwrite, replay or reset |
| Byte-identical leaf no-op and actual changed leaf | Actual serialization comparison stays, sticky parent refuses before install, candidate unchanged on refusal. Successful leaf change observable in serialized bytes, not just bool |
| Real one parent across repeated calls | Caller owns one account across first successful edit and later refusal, existing successful prefix remains debited. Compare old fresh-root path only as a discriminating wrong implementation, never as qualification |
| Existing Some Word private callers | C helper and nested recursion preserve the same actual WordOperationWork, ordinary policy refusal and old errors. New public sibling does not replace those calls |
| Native main plus related-story nested Field | Same inherited helper and actual selected story ownership, no extra root, stale identity and old candidate install behavior unchanged |
| Lifetime and compatibility | Public old call still typechecks. New borrowed parent is not retained. Current configured lower/Native/API/installed/WASM applicability and all affected ordinary tests actually compile before runtime evidence |

Do not count existing pre-amendment failures as newly run RED for this API. Genuine local regression provenance and affected checks follow source implementation and current-source authentication. This packet is static contract evidence only.

## HLD, public API and remaining work

Add one exact row for Field::set_nth_legacy_form_value_in_source_order_with_body_work to operative API8/public Rust inventory after adoption. doc(hidden) is additive public surface. Old public APIs and binding entry points stay exact. Include API documentation, packaging/installed/WASM applicability and final three-host SemVer/F321 union. No version bump, release, tag or publication is selected here.

The existing five-file HLD impact remains docs/hld/03-architecture.md, 04-opc-and-packaging.md, 10-bindings-spec.md, 12-testing-strategy.md and 14-development-backlog.md. Explain the actual shared inherited mutation boundary and error/lifetime behavior only when coherently implemented, with separate Source and Publication roles and ordinary None ownership preserved. No aspiration becomes built-state evidence now.

Different independent review and Root adoption must precede a source grant and author acknowledgment. Actual provider completion/ancestry, source rebind, full FieldStories/layout migration, Q1803, INPUT, local check and regression debt, complete microscope, all current HLD updates, whole LOCAL and final Word/performance/hosted CI/SemVer/release riders remain explicit. This proposal supplies none of those outcomes.


### Complete caller census

```json
{
  "T": [
    {
      "line": 8479,
      "text": "    pub fn set_nth_legacy_form_value_in_source_order("
    },
    {
      "line": 8484,
      "text": "        self.set_nth_legacy_form_value_with_work(remaining, value, None, None)"
    },
    {
      "line": 8487,
      "text": "    pub(crate) fn set_nth_legacy_form_value_with_work("
    },
    {
      "line": 8527,
      "text": "                && field.set_nth_legacy_form_value_with_work("
    },
    {
      "line": 8541,
      "text": "                && field.set_nth_legacy_form_value_with_work("
    },
    {
      "line": 8555,
      "text": "                && field.set_nth_legacy_form_value_with_work("
    }
  ],
  "C": [
    {
      "line": 1485,
      "text": "                    && set_nth_inline_legacy_form(field, &mut remaining, &value, work, capture)?"
    },
    {
      "line": 3260,
      "text": "fn set_nth_inline_legacy_form("
    },
    {
      "line": 3267,
      "text": "    field.set_nth_legacy_form_value_with_work(remaining, value, Some(work), Some(capture))"
    }
  ],
  "F": [
    {
      "line": 929,
      "text": "            if !set_nth_legacy_form_in_body("
    },
    {
      "line": 949,
      "text": "                if set_nth_legacy_form_in_paragraph("
    },
    {
      "line": 1642,
      "text": "        if set_nth_legacy_form_in_paragraph(nested, remaining, value.clone(), body_work)? {"
    },
    {
      "line": 2088,
      "text": "                set_nth_legacy_form_in_paragraph(paragraph, remaining, value.clone(), body_work)?"
    },
    {
      "line": 2160,
      "text": "                        set_nth_legacy_form_in_paragraph(paragraph, remaining, value.clone(), body_work)?"
    },
    {
      "line": 2194,
      "text": "                set_nth_legacy_form_in_paragraph(paragraph, remaining, value.clone(), body_work)?"
    },
    {
      "line": 2224,
      "text": "pub(crate) fn set_nth_legacy_form_in_body("
    },
    {
      "line": 2237,
      "text": "                set_nth_legacy_form_in_paragraph(paragraph, remaining, value.clone(), body_work)?"
    },
    {
      "line": 2240,
      "text": "                set_nth_legacy_form_in_table(table, remaining, value.clone(), body_work)?"
    },
    {
      "line": 2243,
      "text": "                set_nth_legacy_form_in_control(control, remaining, value.clone(), body_work)?"
    },
    {
      "line": 2254,
      "text": "fn set_nth_legacy_form_in_paragraph("
    },
    {
      "line": 2264,
      "text": "            if set_nth_legacy_form_in_control(control, remaining, value.clone(), body_work)? {"
    },
    {
      "line": 2271,
      "text": "                    && set_nth_legacy_form_in_field(field, remaining, value.clone(), body_work)?"
    },
    {
      "line": 2281,
      "text": "fn set_nth_legacy_form_in_field("
    },
    {
      "line": 2286,
      "text": "        .set_nth_legacy_form_value_in_source_order(remaining, &value)"
    },
    {
      "line": 2290,
      "text": "fn set_nth_legacy_form_in_table("
    },
    {
      "line": 2300,
      "text": "            if set_nth_legacy_form_in_control(control, remaining, value.clone(), body_work)? {"
    },
    {
      "line": 2323,
      "text": "            if set_nth_legacy_form_in_control(control, remaining, value.clone(), body_work)? {"
    },
    {
      "line": 2331,
      "text": "                        set_nth_legacy_form_in_paragraph(paragraph, remaining, value.clone(), body_work)?"
    },
    {
      "line": 2334,
      "text": "                        set_nth_legacy_form_in_table(table, remaining, value.clone(), body_work)?"
    },
    {
      "line": 2337,
      "text": "                        set_nth_legacy_form_in_control(control, remaining, value.clone(), body_work)?"
    },
    {
      "line": 2349,
      "text": "fn set_nth_legacy_form_in_control("
    },
    {
      "line": 2375,
      "text": "                set_nth_legacy_form_in_paragraph(paragraph, remaining, value.clone(), body_work)?"
    },
    {
      "line": 2378,
      "text": "                set_nth_legacy_form_in_table(table, remaining, value.clone(), body_work)?"
    },
    {
      "line": 2383,
      "text": "                let changed = set_nth_legacy_form_in_table(&mut table, remaining, value.clone(), body_work)?;"
    },
    {
      "line": 2394,
      "text": "                let changed = set_nth_legacy_form_in_table(&mut table, remaining, value.clone(), body_work)?;"
    },
    {
      "line": 2402,
      "text": "                set_nth_legacy_form_in_control(control, remaining, value.clone(), body_work)?"
    },
    {
      "line": 39184,
      "text": "                set_nth_legacy_form_in_paragraph(paragraph, remaining, value)"
    },
    {
      "line": 39186,
      "text": "            (0, BodyContent::Table(table)) => set_nth_legacy_form_in_table(table, remaining, value),"
    },
    {
      "line": 39188,
      "text": "                set_nth_legacy_form_in_control(control, remaining, value)"
    },
    {
      "line": 39201,
      "text": "                    set_nth_legacy_form_in_paragraph(paragraph, remaining, value.clone())?"
    },
    {
      "line": 39367,
      "text": "                    0 => set_nth_legacy_form_in_body(&mut skipped, &mut with, value.clone()),"
    }
  ]
}
```

### Complete documentary supersession

```json
{
  "finding": "Q1805",
  "original_packet": ".claude/scratch/F-X405-Q1801-legacy-form-order-direction1-20261201",
  "original_manifest_sha256": "96f1d0adbb58863c1cae3ef14a3cd93eb1899ae64eb64e9ad52d82977fcccfb6",
  "original_proposal_sha256": "c39305b4b11cbca19569780b6f9aff268bee12c5024043ce5d12be118a45fe5f",
  "earlier_corrected_manifest_sha256": "80f561c65421ff0caa748fcc98fa088546da902e6082d7bed49840ecc5877bc1",
  "corrected_proposal_sha256": "a1959bfeaf6ab751b0451b0867aa62bb824269720e0b19daa0ca76ec2bf31c73",
  "change": "Only three HLD filenames corrected in proposal. Successor handover/custody disclosure added."
}
```

### Complete adopted F-X405-Q1803-inline-legacy-parent-direction1-20261201

Packet manifest SHA-256 `595e3cd17a3fcc5468ed1af4f5b1d023e809678987593a82463fc7d61b3945ca`.

# Q1803 prospective inherited inline legacy-form mutation

Normal bounded author proposal for different independent review and separate Root adoption. PINS.json records the precise canonical F405 bytes/hash at sealing and immutable Source15 control, Source18 text/Body work and Source27 Native source epochs. Preserve the entire current canonical contract, original A1-A12/T1-T12, all21 selectors/four configurations, numeric profiles, complete LOCAL and final riders. Nothing in this packet is implemented, compiled, run, approved or a new source authority. Moving Source28/55 files are not evidence.

## Actual gap and existing implementation

Aliases C, T, D, F and N resolve to full immutable paths in PINS.json. Frozen F2349 receives real body_work. F2366 selects control.set_inline_legacy_form_value(inline_index,value), an ordinary public API that acquires a separate model Control root at C1451. Native has selected the ordinal using real control boundaries and inline_positions before this call. This gap is distinct from Q1801's lower Field source-order sibling.

C1444-1462 ordinary setter does preflight_inline_fact_copy FIRST, then WordOperationWork::model_fields(writer_field_roots()), then acquire_model_capture with the actual Control owner. Only then it clones self once at the outer mutation level and invokes the private staged algorithm. A false result still finishes the owned account. A true result finishes before installing candidate. Any staged Err escapes before finish and installation. Existing staged projection can itself create its own prepared clone. Do not mistake the single outer candidate requirement for permission to remove the existing staged projection clone.

C1464-1660 is the single substantive mutation algorithm. It derives an actual inline paragraph projection with the supplied Word and Body work, selects in actual source order through C3267 private Field setter with Some(work),Some(capture), normalizes fields only after a real match, groups real shared physical spans, verifies coverage and actual source slice, parses replacement children, and installs staged content/spans/source records/revision rebases/pending edits into the candidate. This algorithm and its old errors are not duplicated or rewritten here.

## Exact additional public signature and shared core

Add this one doc-hidden public method to existing CT_Sdt in existing content_control.rs.

```rust
#[doc(hidden)]
pub fn set_inline_legacy_form_value_with_body_work(
    &mut self,
    ordinal: usize,
    value: LegacyFormFieldValue,
    parent: &crate::document::ParseCaptureWork<'_>,
) -> Result<bool> {
    self.set_inline_legacy_form_value_with_body_parent(ordinal, value, Some(parent))
}
```

Preserve the old public signature exactly. Its body calls the same new private owning/borrowing core with None. The public symbols are entry points of the real candidate mutation. The private core owns the actual shared preflight/work/acquisition/staging/install sequence, so no new construct merely relocates a numerical debit, and no duplicate mutation algorithm is added. Do not make the existing staged method public or expose WordOperationWork or a private debit hook.

```rust
fn set_inline_legacy_form_value_with_body_parent(
    &mut self,
    ordinal: usize,
    value: LegacyFormFieldValue,
    parent: Option<&crate::document::ParseCaptureWork<'_>>,
) -> Result<bool> {
    self.preflight_inline_fact_copy()?;
    let mut work = crate::text::WordOperationWork::model_fields(self.writer_field_roots())?;
    let owned = if parent.is_none() {
        Some(crate::document::acquire_model_capture(&[
            crate::document::HeldModelInput::Word(crate::document::WordOwner::Control(self)),
        ])?)
    } else {
        None
    };
    let capture = parent.or(owned.as_ref()).expect("actual inline legacy Control parent");
    let mut candidate = self.clone();
    let changed = candidate.set_inline_legacy_form_value_staged(
        ordinal, value, &mut work, capture,
    )?;
    if let Some(owned) = &owned {
        owned.finish()?;
    } else {
        capture.check_refusal()?;
    }
    if !changed {
        return Ok(false);
    }
    *self = candidate;
    Ok(true)
}
```

The exact final inherited check is existing public ParseCaptureWork::check_refusal, not a new API, debit, finish, reset or claim that this child owns the account. D6628-6656 shows finish delegates to that status check. The None branch therefore keeps the old owned finish and error semantics. The Some branch only checks the same parent's actual refusal after staged success, before otherwise successful false return or install. Do not add an early check before preflight, Word model construction or staging. Existing substantive inner gates remain exact and can fail at their old reached points.

The parameter is a mandatory existing account. A genuine approved parent whose optional original input is None remains an inherited model account. It does not authorize calling the old public None-root entry. No source identity, Source role, eligibility, raw-map permission, output receipt or additional allowance can be inferred from the parent reference.

## Caller migration and unchanged callers

Change F2366 only to set_inline_legacy_form_value_with_body_work(inline_index,value,body_work), with the same map_err(Into::into), selected inline ordinal, moved value, content position and return. Do not re-run inline_positions enumeration, decrement remaining again, retry the ordinary API, acquire a new owner or finish Native's parent here. Preserve all upstream same-parent model/related story traversal and row/cell candidate install behavior.

| Frozen caller or implementation | Disposition |
|---|---|
| C1444 old public declaration | Exact signature, delegate once to shared private core with None |
| New public sibling | Delegate once with Some actual mandatory parent |
| C1455 sole old staged call | Move the same single call into shared core, same reached order and one outer candidate |
| C1464 staged definition | Exact signature/body/old result policy, no new root or algorithm |
| C1485 and C3267 selected Field calls | Keep Some Word work and Some same capture. Q1801 is not a substitute for this private channel |
| C1702 inline_runs_as_paragraph_in | Existing supplied channels, projection/source/coverage rules and internal prepared clone unchanged |
| C1692 ordinary inline projection API | Separate ordinary owning operation, not migrated as collateral |
| C1662 preflight and C2874 roots | Exact actual traversal, held model validation, original resource runs/revisions and Word root order |
| F2366 Native inherited setter | Migrate to sibling once with same parent |
| F2264,2300,2323,2337,2349,2402 upstream control traversal | Same source order, counter and parent. Partial migration tests remain original F405 debt |
| T53206 ordinary no-op test and T53213 ordinary changed-value test | Preserve old ordinary public calls and full actual serialization/reopen expectations, no parent fabricated for legacy tests |

CALLERS.json is the complete exact-symbol census in the selected immutable inputs. The read-only inline_legacy_form_fields_with_content_indices used by Native to establish positions remains separate and unchanged by this setter closure. Its consumer obligations stay in the existing F405 contract. Coherent current-source exact-symbol census is mandatory before grant/adoption into source. A separate additional inherited caller cannot silently choose a fresh local root.

## Error order, mutation and lifetime laws

Preflight C1662 validates actual held model and inline copy resources, including original resource runs, nested controls and revision runs. Preserve its errors before model_fields and before acquisition/status. Then model_fields uses actual writer_field_roots in existing order. If old preflight or Word work fails while inherited parent is sticky, that actual earlier error wins. Do not duplicate preflight in the public sibling. Staged projection's existing second preflight at C1716 stays because it is an existing different reached boundary, not a new duplicate introduced here.

For None, actual Control acquisition stays after both preflight and Word model work. If it fails, no outer clone has happened. For Some, skip only that local acquisition and local finish. Word policy remains a separately created real local WordOperationWork exactly as the old public operation creates it. Body sharing does not merge policy units, bypass Word limits or introduce a public Word work operand.

Candidate staging may perform real work and locally mutate candidate before a later Err. The old self remains unchanged because only complete true plus successful final gate installs candidate. False also discards candidate and leaves self unchanged. This does not roll back shared Body work, Word work or earlier effects in the caller's remaining counter. Native decrements earlier owners before selecting this control. Preserve those effects. No full outer document transaction is invented.

Ordinal out-of-range, zero inline owners, no projection and no matching legacy form remain false when genuinely healthy, not fabricated errors or early returns. Existing staged no-content gate C1713 and all ordinary error paths remain reached as before. An inherited sticky account cannot turn an otherwise successful false or install into success. Actual earlier staged malformed/type/coverage/source/publication errors keep precedence and do not get overwritten by a catch/finalizer. No error-string classifier, suppression, callback relabel or new error type.

All span cardinality checks, physical-source equality C1550 onward, independently owned control/field/revision rejection, XML child parsing, sources, revision offsets, pending edits and reverse splice order stay exact. No new flattening, arbitrary XML wrapper, detached model clone, source regeneration, optimistic Source flag or fake successful capture is selected. Equal field bytes remain distinct actual owners.

The parent is borrowed only during the operation and existing staged descendants. Nothing stores the parent, Word work, borrowed projection or scope in CT_Sdt, Native handles, candidate or output. Both entries return owned bool. No new lifetime parameter/generic or output carrier is required. Retain all old internal clones and errors at their exact points rather than adding clone/reset/replay to appease borrow checking.

## Prospective discriminating test obligations

No test here is run or claimed RED/GREEN. Use actual existing test modules and genuine accounts, never fabricated source records, typed slots or quota retuning.

| Fixture/condition | Required observation and discriminator |
|---|---|
| Zero runs / no projected Field | Healthy Some and genuine model None contexts return false with unchanged Control. Sticky parent returns refusal before false. Reject early false bypass |
| One selected legacy field | True and exact same output bytes/value as ordinary None API on an equivalent actual owner, with shared parent continuity |
| Many identical legacy fields plus prefix/suffix/ordinary Field | Only requested physical occurrence changes, source ownership stays distinct, reopen proves unchanged adjacent fields. Preserve T53175-53242 controls |
| Out-of-range ordinal | False and unchanged Control, correct upstream counter, with final sticky refusal as applicable |
| Raw-only and structured nested instructions | Preserve actual staged/private source-order policy, no cached count shortcuts or extra selection |
| Preflight model/copy failure plus sticky Body | Old preflight error wins, no outer install or new earlier gate |
| Word model_fields failure plus sticky Body | Old Word policy error wins after preflight. No borrowed-account shortcut omits Word work |
| Malformed selected owner and incompatible value kind | Same reached staged ordinary error and no Control install, parent prefix not refunded |
| Shared span and canonical typed owner | Both actual branches retain exact extent/cardinality/source association, no duplicated replacement or lost neighbor |
| Coverage/source mismatch and owned field/control/revision crossing | Actual old errors remain, candidate discarded and original content/source records/revisions/pending edits unchanged |
| Failure late in replacement parsing/splicing preparation | Actual incurred Body work survives and self remains unchanged. Reject install-before-final-status or catch-and-false |
| Successful no-op true and real changed true | Same old bool behavior determined by existing staged algorithm, actual bytes checked. A byte-identical selected value is not silently changed to false |
| Parent becomes refused during real staged work | No candidate commit or successful false. Preserve prior completed caller prefix and actual shared spent work |
| Two inherited calls under one genuine parent | First actual work remains charged before second refusal. No local reacquisition, finish, reset or replay |
| Ordinary API compatibility | Original signatures/calls and T53206/53213 serialization and reopen expectations survive. Old owned acquisition and finish occur only on ordinary path |
| Native main/related inline control | Actual F2366 helper receives same parent, ordinal and value. Root/selection lifetime and source-policy distinctions remain existing contract |
| Borrow/typecheck and configured consumers | Lower and Native all-target applicability, ordinary tests, installed/API/WASM/package surfaces actually typecheck at coherent current source before claiming runtime |

Test malformed/model/Word failure precedence only with concrete existing failure fixtures and actual execution, not a new test-only fake failure channel. Existing static errors are not new runtime proof. Parent refusal must come from genuine existing accounting state and actual work, without extra allowance or arbitrary quota calibration.

## HLD, public inventory and completion debt

Add exactly one public additive doc-hidden Rust API8 row for CT_Sdt::set_inline_legacy_form_value_with_body_work with the signature above. Include API docs, ordinary compatibility and installed/package/WASM applicability in the eventual final three-host SemVer/F321 union. Existing public source signatures, Body field break, Native/Python/CLI entry points, fixed profiles and Q1792/Q1798/Q1799/Q1801 contracts stay exact. No version/tag/publication action occurs here.

Keep the actual five-file impact list: docs/hld/03-architecture.md, docs/hld/04-opc-and-packaging.md, docs/hld/10-bindings-spec.md, docs/hld/12-testing-strategy.md and docs/hld/14-development-backlog.md. Describe the actual shared candidate mutation/account ownership only after coherent implementation. Do not write future completion into HLD now.

Different independent contract review, Root adoption and explicit source grant are prerequisites. Actual current-source acknowledgment/census, original ordinary-test migrations, provider completion and ancestry, INPUT, all local qualification, full microscope, full FieldStories/layout closure, HLD, Word/performance/hosted CI and SemVer/release gates remain separate pending obligations. This packet resolves none by prose.


### Complete caller census

```json
{
  "C": [
    {
      "line": 1444,
      "text": "    pub fn set_inline_legacy_form_value("
    },
    {
      "line": 1455,
      "text": "        if !candidate.set_inline_legacy_form_value_staged(ordinal, value, &mut work, &capture)? {"
    },
    {
      "line": 1464,
      "text": "    fn set_inline_legacy_form_value_staged("
    },
    {
      "line": 1485,
      "text": "                    && set_nth_inline_legacy_form(field, &mut remaining, &value, work, capture)?"
    },
    {
      "line": 1662,
      "text": "    fn preflight_inline_fact_copy(&self) -> Result<()> {"
    },
    {
      "line": 1702,
      "text": "    fn inline_runs_as_paragraph_in("
    },
    {
      "line": 2874,
      "text": "    pub(crate) fn writer_field_roots(&self) -> Vec<&Field> {"
    },
    {
      "line": 3260,
      "text": "fn set_nth_inline_legacy_form("
    }
  ],
  "T": [
    {
      "line": 53206,
      "text": "            .set_inline_legacy_form_value(1, LegacyFormFieldValue::Text(\"same\".into()))"
    },
    {
      "line": 53213,
      "text": "                .set_inline_legacy_form_value("
    }
  ],
  "F": [
    {
      "line": 2243,
      "text": "                set_nth_legacy_form_in_control(control, remaining, value.clone(), body_work)?"
    },
    {
      "line": 2264,
      "text": "            if set_nth_legacy_form_in_control(control, remaining, value.clone(), body_work)? {"
    },
    {
      "line": 2300,
      "text": "            if set_nth_legacy_form_in_control(control, remaining, value.clone(), body_work)? {"
    },
    {
      "line": 2323,
      "text": "            if set_nth_legacy_form_in_control(control, remaining, value.clone(), body_work)? {"
    },
    {
      "line": 2337,
      "text": "                        set_nth_legacy_form_in_control(control, remaining, value.clone(), body_work)?"
    },
    {
      "line": 2349,
      "text": "fn set_nth_legacy_form_in_control("
    },
    {
      "line": 2366,
      "text": "                    .set_inline_legacy_form_value(inline_index, value)"
    },
    {
      "line": 2402,
      "text": "                set_nth_legacy_form_in_control(control, remaining, value.clone(), body_work)?"
    },
    {
      "line": 39188,
      "text": "                set_nth_legacy_form_in_control(control, remaining, value)"
    }
  ]
}
```


## Q-S961-INT-1804, Root adopted bounded warning cleanup and file scope

Root adopts the complete corrected warning proposal after independent pass2 `.claude/reviews/F-X405-Q1804-warning-census-contract-pass-2.md`, SHA-256 `7f7e90da129ab57a9eb7f2ba9493c75c66fb0a88e0ec4666456bd339919431f2`, reports0 defects,0 smells and0 nitpicks. Original immutable census manifest `3eb374178500d253d7bf7b00fff4208fe81b5f1344303fabdfb633763fdab269` and documentary successor `80cadb55666cc7629627cd337cf8b30f56e2d5f6f7e2dbb7412ff34eeb1a7fcb` retain the complete191-Rust source authority. The prior824916-byte329 contract remains an exact prefix, including Source29 source epoch. This closes documentary Q1811 only and adds prospective cleanup obligations, not source or strict-gate acceptance.

The existing Drawing, Ruby and Glossary files are added for the exact warning-only edits below. Match actual implementation owner and frozen body, never a global name replacement. CT_RubyPr::from_raw160 and its live production caller464 remain ordinary. Keep HeldModelInput::DocPart and real whole-Glossary traversal. Separate functional Q1810 requires a complete original-input and caller contract before source work, and this cleanup grants no replacement API or input-domain change. Re-census against coherent current Source29 before editing, preserve actual substantive core bodies and all test behavior, and obtain affected review plus scoped strict/configuration evidence.

### Complete adopted corrected proposal

# Q1804 private warning cleanup proposal and separate DocPart frontier

Normal bounded scratch author proposal for different independent review and Root adoption. No source grant, second plan or implementation. Canonical F405 is824916 bytes at3293050c. Its full prior contract, both adopted legacy setter additions, all acceptance criteria, profiles, complete LOCAL/four configurations, strict warning gate, broader producer closure, HLD and final riders remain exact.

## Immutable evidence and cfg scope

CHECK3 manifestbd12d6bc765ede73abcd4c7cc1972bae2cad94046399be023b2bd1e35e35877e is fully authenticated. Actual child5995 was waited, exit0, guarded355 source/30 config/5 HLD, ordinary default all-target check of lower/Layout/Native. Its5920-byte stderr06467a83 contains seven lower lib warning groups and ten Native lib warning groups. Lower lib-test has five groups, Native lib-test ten duplicates. This historical compilation is not strict lint or runtime and does not qualify Source29.

All191 Rust files in the exact Source28 complete355 roster were statically searched. Zero Rust inputs are unresolved. SOURCE-INPUTS.json pins every full image or immutable git blob, hashes/bytes and commit where applicable.161 files match immutable git commit510278318595a5a459180c959e558125b32a06d9 exactly. Thirty changed inputs match authenticated earlier F405 capsules, including Source28 NativeDoc/Field/lowerText, Source26 lowerDoc, Source15 Control, Source17 Drawing/Glossary and Source9 Ruby. Source29 writer and moving Source55/currenttree are not authority. PINS.json authenticates all supplying capsule manifests and actual CHECK3. No product tools or executables were run.

RAW-CALLS records broad exact-token search, including names reused by unrelated types. QUALIFIED-CALLS resolves the warned type/definition and carries every actual call, nearest function and test cfg basis. Retained production cores have a separate complete exact-token census. Do not treat unrelated CT_P, math/revision Field::from_raw or lower revision prepare_semantic names as consumers of the warned Native/CT_R/Ruby facade. The distinct CT_RubyPr::from_raw production helper is excluded from CT_Ruby facade call counts and remains available to its real production caller. All source branches were searched regardless of cfg feature, including existing test modules and integration binaries. This static census and recorded config30 do not replace actually compiling all configured feature sets.

## Thirteen private facades with no actual caller

Propose removal of ONLY the following existing private function definitions after independent review and a source grant. No call-site or substantive core behavior changes. Their exact-token census has one definition and no invocation in any of191 Rust inputs, except CT_R's unused prefix facade delegates to the test-only root facade as described below. No cfg(test) or allow attribute should retain a dead facade merely to silence it.

| Existing file and line | Narrow proposed deletion | Substantive implementation retained |
|---|---|---|
| content_control.rs3187 | parse_inline_run | parse_inline_run_with_property and all actual production parsing callers |
| text.rs11049 | CT_R::from_xml_with_prefixes | CT_R::from_xml_with_prefixes_and_root_in and property observation core. Remove this unused adapter before test-gating its child facade |
| text.rs31749 | retained_raw_roots | retained_root_plan and emit_retained_roots, actual planning/emission callers unchanged |
| glossary.rs70 | GlossaryXml::append_slice | append, append_retained and actual glossary edit/splice/map/event logic, Range import still required elsewhere |
| Native document.rs22639 | prepare_semantic_run_projection | _in core and real supplied capture callers |
| Native document.rs22671 | prepare_semantic_control_projection | _in core and real supplied capture callers |
| Native document.rs22693 | prepare_semantic_table_projection | _in core and real supplied capture callers |
| Native document.rs22705 | prepare_semantic_row_projection | _in core and real supplied capture callers |
| Native document.rs22717 | prepare_semantic_cell_projection | _in core and real supplied capture callers |
| Native document.rs59458 | layout_story_body | layout_story_body_in, real caller's current story/context selection |
| Native field.rs3111 | navigation_exclusions_for_input | navigation_exclusions_for_input_in and actual LayoutInput/context/sequence work |
| Native field.rs26522 | parsed_physical_field_paragraph | _in core, parse then physical projection order and selected capture |
| Native field.rs27049 | paragraph_fragment_with_bindings | _in core, exact escaped values, real namespace admission and output |

All paths above are under crates/rdocx-oxml/src unless marked Native, which means crates/rdocx/src. SOURCE-INPUTS and SOURCE-EXCERPTS give exact full paths. No public signatures disappear. pub(crate) remains private outside its crate. Deleting these never-invoked frontends cannot justify editing old tests, changing errors, replacing a real parent, or simplifying core algorithms.

## Three genuinely test-only facades

| Exact warned facade | Actual consumers and cfg | Proposed disposition |
|---|---|---|
| Drawing CT_Drawing::from_xml_with_prefixes at drawing.rs2402 | Lower document.rs21771 inside tests module16998, plus drawing.rs2761,2798,2896,3272 inside tests module2697. Five actual calls, including shared test parser. No production call | Add cfg(test) to this existing private facade only. Preserve all five calls and None/None/None delegation to production from_xml_with_prefixes_in |
| Ruby CT_Ruby::from_raw at ruby.rs419 | Twenty actual lower document test calls at25386,25421,25433,25465,25513,25564,25600,25626,25654,25723,25755,25787,25826,25851,25886,25898,25928,25969,37782,37860 inside test module16998, plus ruby.rs787/822 inside test module781.22 actual calls. ruby.rs160 defines the distinct production CT_RubyPr::from_raw helper, called at464 and preserved | Add cfg(test) only to this existing facade. Preserve all22 calls and None input/text-facts/capture forwarding. Production from_raw_with_texts stays ordinary |
| CT_R::from_xml_with_prefixes_and_root at text.rs11056 | Four lower document test calls24802,24862,24925,26006 inside module16998. Its only other current caller is the unused CT_R prefix facade at text.rs11053 | First remove the genuinely unused prefix facade. Then cfg(test) this existing root facade only, retaining four ordinary None-context test probes and actual _in core |

These three choices are earned by named actual consumers, not blanket gating. Public CT_Drawing::from_xml and production lower CT_R/CT_Ruby parser cores remain available in every existing configuration. Do not migrate ordinary diagnostic tests to a fake acquired parent or change their None behavior merely to remove a facade. CT_P's similarly named methods stay entirely unchanged. No new parser, feature flag or public API is selected.

## Unused body_work is an already adopted functional seam

Native field.rs2284's unused variable is caused by field.rs2286 selecting the ordinary lower setter. Q1801 already adopted the substantive inherited sibling and actual same-parent caller migration. Q1803 separately adopted the inline-control setter. Source29 is actively implementing those, so this packet neither reads it nor claims warnings are removed there. Do not rename body_work to underscore, suppress it, remove the operand or reintroduce an ordinary root. Its closure belongs to actual Source29/current-source rebind and qualification, not a new cleanup mechanism.

## Scope and preservation contract

Native document.rs/field.rs, lower text.rs/content_control.rs/document.rs are already granted elsewhere, but this packet itself grants no edit. Warning cleanup additionally touches ONLY existing drawing.rs for one test cfg, existing ruby.rs for one test cfg and existing glossary.rs for the one unused append_slice deletion. Request a narrow reviewed scope grant for those three files before editing if not already present. The separate functional DocPart frontier below does not grant more glossary/document/building_block edits.

For actual source preparation, rebind every definition and call to coherent Source29 or later, preserve all old public signatures, test names/order/literals and all existing core bodies byte-exact except separately authorized product changes. Show deleted definitions only, three exact cfg(test) attributes and no source feature/profile/snapshot changes. Preserve Native lower/upper work channels and ordinary error order. No allows, underscore masking, feature gate, generic, trait, source file/module, numerical hook or new API. No generated adapters or controllers are needed.

After separately reviewed source, perform the currently required ordinary lower/Layout/Native all-target and configured checks once under Root's lane, then applicable strict warning/clippy gates and genuine full microscope. No successful result is supplied by this author packet. Broader caller/producer/accounting, actual regressions, INPUT/HLD/final feature debt remains open. Thirteen deletions plus three test cfg choices alone do not close strict warnings while DocPart's needed producer remains unwired.


### Complete qualified caller inventory

```json
{
  "parse_inline_run": [
    {
      "path": "crates/rdocx-oxml/src/content_control.rs",
      "line": 3187,
      "text": "fn parse_inline_run(",
      "nearby": "3181:             StorySdtOwner::Row => Self::Row,\n3182:             StorySdtOwner::Inline => Self::Inline,\n3183:         }\n3184:     }\n3185: }\n3186: \n3187: fn parse_inline_run(\n3188:     xml: &[u8],\n3189:     inherited: &[String],\n3190:     input: Option<&crate::document::WordFieldInput>,\n3191:     text_facts: Option<&mut Vec<crate::text::ParsedWordText>>,",
      "nearest_function_header": "3187: fn parse_inline_run(",
      "cfg_basis": "ordinary definition/call, no local cfg(test) exclusion identified in cited extent"
    }
  ],
  "append_slice": [
    {
      "path": "crates/rdocx-oxml/src/glossary.rs",
      "line": 70,
      "text": "    fn append_slice(&mut self, other: &Self, range: Range<usize>) -> Result<()> {",
      "nearby": "64:             self.events.extend(other.events);\n65:         }\n66:         self.bytes.extend(other.bytes);\n67:         Ok(())\n68:     }\n69: \n70:     fn append_slice(&mut self, other: &Self, range: Range<usize>) -> Result<()> {\n71:         let offset = self.bytes.len();\n72:         if let Some(map) = &mut self.source_map {\n73:             map.extend(\n74:                 &other",
      "nearest_function_header": "70: fn append_slice(&mut self, other: &Self, range: Range<usize>) -> Result<()> {",
      "cfg_basis": "ordinary definition/call, no local cfg(test) exclusion identified in cited extent"
    }
  ],
  "retained_raw_roots": [
    {
      "path": "crates/rdocx-oxml/src/text.rs",
      "line": 31749,
      "text": "pub(crate) fn retained_raw_roots<'a>(",
      "nearby": "31743:         destination.push(*binding);\n31744:     }\n31745:     let plan = retained_root_plan(raw, word_prefixes, &destination, budget)?;\n31746:     Ok(Some(plan))\n31747: }\n31748: \n31749: pub(crate) fn retained_raw_roots<'a>(\n31750:     raw: &'a [u8],\n31751:     prefixes: &[String],\n31752:     destination: &[(&str, &str)],\n31753:     budget: usize,",
      "nearest_function_header": "31749: pub(crate) fn retained_raw_roots<'a>(",
      "cfg_basis": "ordinary definition/call, no local cfg(test) exclusion identified in cited extent"
    }
  ],
  "prepare_semantic_run_projection": [
    {
      "path": "crates/rdocx-oxml/src/revision.rs",
      "line": 1911,
      "text": "        prepare_semantic_run_projection(run, capture)?;",
      "nearby": "1905:         }\n1906:     }\n1907:     for (_, _, _, control) in &mut value.content_controls {\n1908:         prepare_semantic_control_projection(control, capture)?;\n1909:     }\n1910:     for run in &mut value.runs {\n1911:         prepare_semantic_run_projection(run, capture)?;\n1912:     }\n1913:     Ok(())\n1914: }\n1915: ",
      "nearest_function_header": "1901: pub(crate) fn prepare_semantic_paragraph_projection(value: &mut CT_P, capture: Option<&crate::document::ParseCaptureWork<'_>>) -> crate::Result<()> {",
      "cfg_basis": "ordinary definition/call, no local cfg(test) exclusion identified in cited extent"
    },
    {
      "path": "crates/rdocx-oxml/src/revision.rs",
      "line": 1916,
      "text": "fn prepare_semantic_run_projection(value: &mut CT_R, capture: Option<&crate::document::ParseCaptureWork<'_>>) -> crate::Result<()> {",
      "nearby": "1910:     for run in &mut value.runs {\n1911:         prepare_semantic_run_projection(run, capture)?;\n1912:     }\n1913:     Ok(())\n1914: }\n1915: \n1916: fn prepare_semantic_run_projection(value: &mut CT_R, capture: Option<&crate::document::ParseCaptureWork<'_>>) -> crate::Result<()> {\n1917:     for drawing in value\n1918:         .content\n1919:         .iter_mut()\n1920:         .filter_map(|content| {",
      "nearest_function_header": "1916: fn prepare_semantic_run_projection(value: &mut CT_R, capture: Option<&crate::document::ParseCaptureWork<'_>>) -> crate::Result<()> {",
      "cfg_basis": "ordinary definition/call, no local cfg(test) exclusion identified in cited extent"
    },
    {
      "path": "crates/rdocx-oxml/src/revision.rs",
      "line": 1958,
      "text": "            SdtContent::Run(r) => prepare_semantic_run_projection(r, capture)?,",
      "nearby": "1952:     for child in &mut value.content {\n1953:         match child {\n1954:             SdtContent::Paragraph(p) => prepare_semantic_paragraph_projection(p, capture)?,\n1955:             SdtContent::Table(t) => prepare_semantic_table_projection(t, capture)?,\n1956:             SdtContent::Row(r) => prepare_semantic_row_projection(r, capture)?,\n1957:             SdtContent::Cell(c) => prepare_semantic_cell_projection(c, capture)?,\n1958:             SdtContent::Run(r) => prepare_semantic_run_projection(r, capture)?,\n1959:             SdtContent::ContentControl(c) => prepare_semantic_control_projection(c, capture)?,\n1960:             SdtContent::RawXml(_) => {}\n1961:         }\n1962:     }",
      "nearest_function_header": "1946: fn prepare_semantic_control_projection(value: &mut CT_Sdt, capture: Option<&crate::document::ParseCaptureWork<'_>>) -> crate::Result<()> {",
      "cfg_basis": "ordinary definition/call, no local cfg(test) exclusion identified in cited extent"
    },
    {
      "path": "crates/rdocx/src/document.rs",
      "line": 22639,
      "text": "fn prepare_semantic_run_projection(value: &mut CT_R) -> Result<()> { prepare_semantic_run_projection_in(value, None) }",
      "nearby": "22633:     for run in &mut value.runs {\n22634:         prepare_semantic_run_projection_in(run, capture)?;\n22635:     }\n22636:     Ok(())\n22637: }\n22638: \n22639: fn prepare_semantic_run_projection(value: &mut CT_R) -> Result<()> { prepare_semantic_run_projection_in(value, None) }\n22640: \n22641: fn prepare_semantic_run_projection_in(value: &mut CT_R, capture: Option<&rdocx_oxml::document::ParseCaptureWork<'_>>) -> Result<()> {\n22642:     for drawing in value\n22643:         .content",
      "nearest_function_header": "22639: fn prepare_semantic_run_projection(value: &mut CT_R) -> Result<()> { prepare_semantic_run_projection_in(value, None) }",
      "cfg_basis": "ordinary definition/call, no local cfg(test) exclusion identified in cited extent"
    }
  ],
  "prepare_semantic_control_projection": [
    {
      "path": "crates/rdocx-oxml/src/revision.rs",
      "line": 1908,
      "text": "        prepare_semantic_control_projection(control, capture)?;",
      "nearby": "1902:     for (_, _, revision) in &mut value.revisions {\n1903:         if let Some(paragraph) = revision.physical_content_paragraph_mut_in(capture)? {\n1904:             prepare_semantic_paragraph_projection(paragraph, capture)?;\n1905:         }\n1906:     }\n1907:     for (_, _, _, control) in &mut value.content_controls {\n1908:         prepare_semantic_control_projection(control, capture)?;\n1909:     }\n1910:     for run in &mut value.runs {\n1911:         prepare_semantic_run_projection(run, capture)?;\n1912:     }",
      "nearest_function_header": "1901: pub(crate) fn prepare_semantic_paragraph_projection(value: &mut CT_P, capture: Option<&crate::document::ParseCaptureWork<'_>>) -> crate::Result<()> {",
      "cfg_basis": "ordinary definition/call, no local cfg(test) exclusion identified in cited extent"
    },
    {
      "path": "crates/rdocx-oxml/src/revision.rs",
      "line": 1946,
      "text": "fn prepare_semantic_control_projection(value: &mut CT_Sdt, capture: Option<&crate::document::ParseCaptureWork<'_>>) -> crate::Result<()> {",
      "nearby": "1940:             }\n1941:         }\n1942:     }\n1943:     Ok(())\n1944: }\n1945: \n1946: fn prepare_semantic_control_projection(value: &mut CT_Sdt, capture: Option<&crate::document::ParseCaptureWork<'_>>) -> crate::Result<()> {\n1947:     for (_, revision) in value.physical_revisions_mut() {\n1948:         if let Some(paragraph) = revision.physical_content_paragraph_mut_in(capture)? {\n1949:             prepare_semantic_paragraph_projection(paragraph, capture)?;\n1950:         }",
      "nearest_function_header": "1946: fn prepare_semantic_control_projection(value: &mut CT_Sdt, capture: Option<&crate::document::ParseCaptureWork<'_>>) -> crate::Result<()> {",
      "cfg_basis": "ordinary definition/call, no local cfg(test) exclusion identified in cited extent"
    },
    {
      "path": "crates/rdocx-oxml/src/revision.rs",
      "line": 1959,
      "text": "            SdtContent::ContentControl(c) => prepare_semantic_control_projection(c, capture)?,",
      "nearby": "1953:         match child {\n1954:             SdtContent::Paragraph(p) => prepare_semantic_paragraph_projection(p, capture)?,\n1955:             SdtContent::Table(t) => prepare_semantic_table_projection(t, capture)?,\n1956:             SdtContent::Row(r) => prepare_semantic_row_projection(r, capture)?,\n1957:             SdtContent::Cell(c) => prepare_semantic_cell_projection(c, capture)?,\n1958:             SdtContent::Run(r) => prepare_semantic_run_projection(r, capture)?,\n1959:             SdtContent::ContentControl(c) => prepare_semantic_control_projection(c, capture)?,\n1960:             SdtContent::RawXml(_) => {}\n1961:         }\n1962:     }\n1963:     Ok(())",
      "nearest_function_header": "1946: fn prepare_semantic_control_projection(value: &mut CT_Sdt, capture: Option<&crate::document::ParseCaptureWork<'_>>) -> crate::Result<()> {",
      "cfg_basis": "ordinary definition/call, no local cfg(test) exclusion identified in cited extent"
    },
    {
      "path": "crates/rdocx-oxml/src/revision.rs",
      "line": 1968,
      "text": "        prepare_semantic_control_projection(control, capture)?;",
      "nearby": "1962:     }\n1963:     Ok(())\n1964: }\n1965: \n1966: fn prepare_semantic_table_projection(value: &mut CT_Tbl, capture: Option<&crate::document::ParseCaptureWork<'_>>) -> crate::Result<()> {\n1967:     for (_, _, control) in &mut value.content_controls {\n1968:         prepare_semantic_control_projection(control, capture)?;\n1969:     }\n1970:     for row in &mut value.rows {\n1971:         prepare_semantic_row_projection(row, capture)?;\n1972:     }",
      "nearest_function_header": "1966: fn prepare_semantic_table_projection(value: &mut CT_Tbl, capture: Option<&crate::document::ParseCaptureWork<'_>>) -> crate::Result<()> {",
      "cfg_basis": "ordinary definition/call, no local cfg(test) exclusion identified in cited extent"
    },
    {
      "path": "crates/rdocx-oxml/src/revision.rs",
      "line": 1978,
      "text": "        prepare_semantic_control_projection(control, capture)?;",
      "nearby": "1972:     }\n1973:     Ok(())\n1974: }\n1975: \n1976: fn prepare_semantic_row_projection(value: &mut CT_Row, capture: Option<&crate::document::ParseCaptureWork<'_>>) -> crate::Result<()> {\n1977:     for (_, _, control) in &mut value.content_controls {\n1978:         prepare_semantic_control_projection(control, capture)?;\n1979:     }\n1980:     for cell in &mut value.cells {\n1981:         prepare_semantic_cell_projection(cell, capture)?;\n1982:     }",
      "nearest_function_header": "1976: fn prepare_semantic_row_projection(value: &mut CT_Row, capture: Option<&crate::document::ParseCaptureWork<'_>>) -> crate::Result<()> {",
      "cfg_basis": "ordinary definition/call, no local cfg(test) exclusion identified in cited extent"
    },
    {
      "path": "crates/rdocx-oxml/src/revision.rs",
      "line": 1991,
      "text": "            CellContent::ContentControl(c) => prepare_semantic_control_projection(c, capture)?,",
      "nearby": "1985: \n1986: fn prepare_semantic_cell_projection(value: &mut CT_Tc, capture: Option<&crate::document::ParseCaptureWork<'_>>) -> crate::Result<()> {\n1987:     for content in &mut value.content {\n1988:         match content {\n1989:             CellContent::Paragraph(p) => prepare_semantic_paragraph_projection(p, capture)?,\n1990:             CellContent::Table(t) => prepare_semantic_table_projection(t, capture)?,\n1991:             CellContent::ContentControl(c) => prepare_semantic_control_projection(c, capture)?,\n1992:         }\n1993:     }\n1994:     Ok(())\n1995: }",
      "nearest_function_header": "1986: fn prepare_semantic_cell_projection(value: &mut CT_Tc, capture: Option<&crate::document::ParseCaptureWork<'_>>) -> crate::Result<()> {",
      "cfg_basis": "ordinary definition/call, no local cfg(test) exclusion identified in cited extent"
    },
    {
      "path": "crates/rdocx-oxml/src/revision.rs",
      "line": 2068,
      "text": "            BodyContent::ContentControl(c) => prepare_semantic_control_projection(c, capture)?,",
      "nearby": "2062:         if !semantic_projection_may_touch(value) {\n2063:             continue;\n2064:         }\n2065:         match std::sync::Arc::make_mut(value) {\n2066:             BodyContent::Paragraph(p) => prepare_semantic_paragraph_projection(p, capture)?,\n2067:             BodyContent::Table(t) => prepare_semantic_table_projection(t, capture)?,\n2068:             BodyContent::ContentControl(c) => prepare_semantic_control_projection(c, capture)?,\n2069:             BodyContent::RawXml(_) => {}\n2070:         }\n2071:     }\n2072:     Ok(())",
      "nearest_function_header": "2058: fn prepare_semantic_body_projection(",
      "cfg_basis": "ordinary definition/call, no local cfg(test) exclusion identified in cited extent"
    },
    {
      "path": "crates/rdocx/src/document.rs",
      "line": 22671,
      "text": "fn prepare_semantic_control_projection(value: &mut CT_Sdt) -> Result<()> { prepare_semantic_control_projection_in(value, None) }",
      "nearby": "22665:             }\n22666:         }\n22667:     }\n22668:     Ok(())\n22669: }\n22670: \n22671: fn prepare_semantic_control_projection(value: &mut CT_Sdt) -> Result<()> { prepare_semantic_control_projection_in(value, None) }\n22672: \n22673: fn prepare_semantic_control_projection_in(value: &mut CT_Sdt, capture: Option<&rdocx_oxml::document::ParseCaptureWork<'_>>) -> Result<()> {\n22674:     for (_, revision) in value.physical_revisions_mut() {\n22675:         if let Some(paragraph) = (match capture { Some(work) => revision.physical_content_paragraph_mut_with_body_work(work), None => revision.physical_content_paragraph_mut() })? {",
      "nearest_function_header": "22671: fn prepare_semantic_control_projection(value: &mut CT_Sdt) -> Result<()> { prepare_semantic_control_projection_in(value, None) }",
      "cfg_basis": "ordinary definition/call, no local cfg(test) exclusion identified in cited extent"
    }
  ],
  "prepare_semantic_table_projection": [
    {
      "path": "crates/rdocx-oxml/src/revision.rs",
      "line": 1955,
      "text": "            SdtContent::Table(t) => prepare_semantic_table_projection(t, capture)?,",
      "nearby": "1949:             prepare_semantic_paragraph_projection(paragraph, capture)?;\n1950:         }\n1951:     }\n1952:     for child in &mut value.content {\n1953:         match child {\n1954:             SdtContent::Paragraph(p) => prepare_semantic_paragraph_projection(p, capture)?,\n1955:             SdtContent::Table(t) => prepare_semantic_table_projection(t, capture)?,\n1956:             SdtContent::Row(r) => prepare_semantic_row_projection(r, capture)?,\n1957:             SdtContent::Cell(c) => prepare_semantic_cell_projection(c, capture)?,\n1958:             SdtContent::Run(r) => prepare_semantic_run_projection(r, capture)?,\n1959:             SdtContent::ContentControl(c) => prepare_semantic_control_projection(c, capture)?,",
      "nearest_function_header": "1946: fn prepare_semantic_control_projection(value: &mut CT_Sdt, capture: Option<&crate::document::ParseCaptureWork<'_>>) -> crate::Result<()> {",
      "cfg_basis": "ordinary definition/call, no local cfg(test) exclusion identified in cited extent"
    },
    {
      "path": "crates/rdocx-oxml/src/revision.rs",
      "line": 1966,
      "text": "fn prepare_semantic_table_projection(value: &mut CT_Tbl, capture: Option<&crate::document::ParseCaptureWork<'_>>) -> crate::Result<()> {",
      "nearby": "1960:             SdtContent::RawXml(_) => {}\n1961:         }\n1962:     }\n1963:     Ok(())\n1964: }\n1965: \n1966: fn prepare_semantic_table_projection(value: &mut CT_Tbl, capture: Option<&crate::document::ParseCaptureWork<'_>>) -> crate::Result<()> {\n1967:     for (_, _, control) in &mut value.content_controls {\n1968:         prepare_semantic_control_projection(control, capture)?;\n1969:     }\n1970:     for row in &mut value.rows {",
      "nearest_function_header": "1966: fn prepare_semantic_table_projection(value: &mut CT_Tbl, capture: Option<&crate::document::ParseCaptureWork<'_>>) -> crate::Result<()> {",
      "cfg_basis": "ordinary definition/call, no local cfg(test) exclusion identified in cited extent"
    },
    {
      "path": "crates/rdocx-oxml/src/revision.rs",
      "line": 1990,
      "text": "            CellContent::Table(t) => prepare_semantic_table_projection(t, capture)?,",
      "nearby": "1984: }\n1985: \n1986: fn prepare_semantic_cell_projection(value: &mut CT_Tc, capture: Option<&crate::document::ParseCaptureWork<'_>>) -> crate::Result<()> {\n1987:     for content in &mut value.content {\n1988:         match content {\n1989:             CellContent::Paragraph(p) => prepare_semantic_paragraph_projection(p, capture)?,\n1990:             CellContent::Table(t) => prepare_semantic_table_projection(t, capture)?,\n1991:             CellContent::ContentControl(c) => prepare_semantic_control_projection(c, capture)?,\n1992:         }\n1993:     }\n1994:     Ok(())",
      "nearest_function_header": "1986: fn prepare_semantic_cell_projection(value: &mut CT_Tc, capture: Option<&crate::document::ParseCaptureWork<'_>>) -> crate::Result<()> {",
      "cfg_basis": "ordinary definition/call, no local cfg(test) exclusion identified in cited extent"
    },
    {
      "path": "crates/rdocx-oxml/src/revision.rs",
      "line": 2067,
      "text": "            BodyContent::Table(t) => prepare_semantic_table_projection(t, capture)?,",
      "nearby": "2061:     for value in values {\n2062:         if !semantic_projection_may_touch(value) {\n2063:             continue;\n2064:         }\n2065:         match std::sync::Arc::make_mut(value) {\n2066:             BodyContent::Paragraph(p) => prepare_semantic_paragraph_projection(p, capture)?,\n2067:             BodyContent::Table(t) => prepare_semantic_table_projection(t, capture)?,\n2068:             BodyContent::ContentControl(c) => prepare_semantic_control_projection(c, capture)?,\n2069:             BodyContent::RawXml(_) => {}\n2070:         }\n2071:     }",
      "nearest_function_header": "2058: fn prepare_semantic_body_projection(",
      "cfg_basis": "ordinary definition/call, no local cfg(test) exclusion identified in cited extent"
    },
    {
      "path": "crates/rdocx/src/document.rs",
      "line": 22693,
      "text": "fn prepare_semantic_table_projection(value: &mut CT_Tbl) -> Result<()> { prepare_semantic_table_projection_in(value, None) }",
      "nearby": "22687:             SdtContent::RawXml(_) => {}\n22688:         }\n22689:     }\n22690:     Ok(())\n22691: }\n22692: \n22693: fn prepare_semantic_table_projection(value: &mut CT_Tbl) -> Result<()> { prepare_semantic_table_projection_in(value, None) }\n22694: \n22695: fn prepare_semantic_table_projection_in(value: &mut CT_Tbl, capture: Option<&rdocx_oxml::document::ParseCaptureWork<'_>>) -> Result<()> {\n22696:     for (_, _, control) in &mut value.content_controls {\n22697:         prepare_semantic_control_projection_in(control, capture)?;",
      "nearest_function_header": "22693: fn prepare_semantic_table_projection(value: &mut CT_Tbl) -> Result<()> { prepare_semantic_table_projection_in(value, None) }",
      "cfg_basis": "ordinary definition/call, no local cfg(test) exclusion identified in cited extent"
    }
  ],
  "prepare_semantic_row_projection": [
    {
      "path": "crates/rdocx-oxml/src/revision.rs",
      "line": 1956,
      "text": "            SdtContent::Row(r) => prepare_semantic_row_projection(r, capture)?,",
      "nearby": "1950:         }\n1951:     }\n1952:     for child in &mut value.content {\n1953:         match child {\n1954:             SdtContent::Paragraph(p) => prepare_semantic_paragraph_projection(p, capture)?,\n1955:             SdtContent::Table(t) => prepare_semantic_table_projection(t, capture)?,\n1956:             SdtContent::Row(r) => prepare_semantic_row_projection(r, capture)?,\n1957:             SdtContent::Cell(c) => prepare_semantic_cell_projection(c, capture)?,\n1958:             SdtContent::Run(r) => prepare_semantic_run_projection(r, capture)?,\n1959:             SdtContent::ContentControl(c) => prepare_semantic_control_projection(c, capture)?,\n1960:             SdtContent::RawXml(_) => {}",
      "nearest_function_header": "1946: fn prepare_semantic_control_projection(value: &mut CT_Sdt, capture: Option<&crate::document::ParseCaptureWork<'_>>) -> crate::Result<()> {",
      "cfg_basis": "ordinary definition/call, no local cfg(test) exclusion identified in cited extent"
    },
    {
      "path": "crates/rdocx-oxml/src/revision.rs",
      "line": 1971,
      "text": "        prepare_semantic_row_projection(row, capture)?;",
      "nearby": "1965: \n1966: fn prepare_semantic_table_projection(value: &mut CT_Tbl, capture: Option<&crate::document::ParseCaptureWork<'_>>) -> crate::Result<()> {\n1967:     for (_, _, control) in &mut value.content_controls {\n1968:         prepare_semantic_control_projection(control, capture)?;\n1969:     }\n1970:     for row in &mut value.rows {\n1971:         prepare_semantic_row_projection(row, capture)?;\n1972:     }\n1973:     Ok(())\n1974: }\n1975: ",
      "nearest_function_header": "1966: fn prepare_semantic_table_projection(value: &mut CT_Tbl, capture: Option<&crate::document::ParseCaptureWork<'_>>) -> crate::Result<()> {",
      "cfg_basis": "ordinary definition/call, no local cfg(test) exclusion identified in cited extent"
    },
    {
      "path": "crates/rdocx-oxml/src/revision.rs",
      "line": 1976,
      "text": "fn prepare_semantic_row_projection(value: &mut CT_Row, capture: Option<&crate::document::ParseCaptureWork<'_>>) -> crate::Result<()> {",
      "nearby": "1970:     for row in &mut value.rows {\n1971:         prepare_semantic_row_projection(row, capture)?;\n1972:     }\n1973:     Ok(())\n1974: }\n1975: \n1976: fn prepare_semantic_row_projection(value: &mut CT_Row, capture: Option<&crate::document::ParseCaptureWork<'_>>) -> crate::Result<()> {\n1977:     for (_, _, control) in &mut value.content_controls {\n1978:         prepare_semantic_control_projection(control, capture)?;\n1979:     }\n1980:     for cell in &mut value.cells {",
      "nearest_function_header": "1976: fn prepare_semantic_row_projection(value: &mut CT_Row, capture: Option<&crate::document::ParseCaptureWork<'_>>) -> crate::Result<()> {",
      "cfg_basis": "ordinary definition/call, no local cfg(test) exclusion identified in cited extent"
    },
    {
      "path": "crates/rdocx/src/document.rs",
      "line": 22705,
      "text": "fn prepare_semantic_row_projection(value: &mut CT_Row) -> Result<()> { prepare_semantic_row_projection_in(value, None) }",
      "nearby": "22699:     for row in &mut value.rows {\n22700:         prepare_semantic_row_projection_in(row, capture)?;\n22701:     }\n22702:     Ok(())\n22703: }\n22704: \n22705: fn prepare_semantic_row_projection(value: &mut CT_Row) -> Result<()> { prepare_semantic_row_projection_in(value, None) }\n22706: \n22707: fn prepare_semantic_row_projection_in(value: &mut CT_Row, capture: Option<&rdocx_oxml::document::ParseCaptureWork<'_>>) -> Result<()> {\n22708:     for (_, _, control) in &mut value.content_controls {\n22709:         prepare_semantic_control_projection_in(control, capture)?;",
      "nearest_function_header": "22705: fn prepare_semantic_row_projection(value: &mut CT_Row) -> Result<()> { prepare_semantic_row_projection_in(value, None) }",
      "cfg_basis": "ordinary definition/call, no local cfg(test) exclusion identified in cited extent"
    }
  ],
  "prepare_semantic_cell_projection": [
    {
      "path": "crates/rdocx-oxml/src/revision.rs",
      "line": 1957,
      "text": "            SdtContent::Cell(c) => prepare_semantic_cell_projection(c, capture)?,",
      "nearby": "1951:     }\n1952:     for child in &mut value.content {\n1953:         match child {\n1954:             SdtContent::Paragraph(p) => prepare_semantic_paragraph_projection(p, capture)?,\n1955:             SdtContent::Table(t) => prepare_semantic_table_projection(t, capture)?,\n1956:             SdtContent::Row(r) => prepare_semantic_row_projection(r, capture)?,\n1957:             SdtContent::Cell(c) => prepare_semantic_cell_projection(c, capture)?,\n1958:             SdtContent::Run(r) => prepare_semantic_run_projection(r, capture)?,\n1959:             SdtContent::ContentControl(c) => prepare_semantic_control_projection(c, capture)?,\n1960:             SdtContent::RawXml(_) => {}\n1961:         }",
      "nearest_function_header": "1946: fn prepare_semantic_control_projection(value: &mut CT_Sdt, capture: Option<&crate::document::ParseCaptureWork<'_>>) -> crate::Result<()> {",
      "cfg_basis": "ordinary definition/call, no local cfg(test) exclusion identified in cited extent"
    },
    {
      "path": "crates/rdocx-oxml/src/revision.rs",
      "line": 1981,
      "text": "        prepare_semantic_cell_projection(cell, capture)?;",
      "nearby": "1975: \n1976: fn prepare_semantic_row_projection(value: &mut CT_Row, capture: Option<&crate::document::ParseCaptureWork<'_>>) -> crate::Result<()> {\n1977:     for (_, _, control) in &mut value.content_controls {\n1978:         prepare_semantic_control_projection(control, capture)?;\n1979:     }\n1980:     for cell in &mut value.cells {\n1981:         prepare_semantic_cell_projection(cell, capture)?;\n1982:     }\n1983:     Ok(())\n1984: }\n1985: ",
      "nearest_function_header": "1976: fn prepare_semantic_row_projection(value: &mut CT_Row, capture: Option<&crate::document::ParseCaptureWork<'_>>) -> crate::Result<()> {",
      "cfg_basis": "ordinary definition/call, no local cfg(test) exclusion identified in cited extent"
    },
    {
      "path": "crates/rdocx-oxml/src/revision.rs",
      "line": 1986,
      "text": "fn prepare_semantic_cell_projection(value: &mut CT_Tc, capture: Option<&crate::document::ParseCaptureWork<'_>>) -> crate::Result<()> {",
      "nearby": "1980:     for cell in &mut value.cells {\n1981:         prepare_semantic_cell_projection(cell, capture)?;\n1982:     }\n1983:     Ok(())\n1984: }\n1985: \n1986: fn prepare_semantic_cell_projection(value: &mut CT_Tc, capture: Option<&crate::document::ParseCaptureWork<'_>>) -> crate::Result<()> {\n1987:     for content in &mut value.content {\n1988:         match content {\n1989:             CellContent::Paragraph(p) => prepare_semantic_paragraph_projection(p, capture)?,\n1990:             CellContent::Table(t) => prepare_semantic_table_projection(t, capture)?,",
      "nearest_function_header": "1986: fn prepare_semantic_cell_projection(value: &mut CT_Tc, capture: Option<&crate::document::ParseCaptureWork<'_>>) -> crate::Result<()> {",
      "cfg_basis": "ordinary definition/call, no local cfg(test) exclusion identified in cited extent"
    },
    {
      "path": "crates/rdocx/src/document.rs",
      "line": 22717,
      "text": "fn prepare_semantic_cell_projection(value: &mut CT_Tc) -> Result<()> { prepare_semantic_cell_projection_in(value, None) }",
      "nearby": "22711:     for cell in &mut value.cells {\n22712:         prepare_semantic_cell_projection_in(cell, capture)?;\n22713:     }\n22714:     Ok(())\n22715: }\n22716: \n22717: fn prepare_semantic_cell_projection(value: &mut CT_Tc) -> Result<()> { prepare_semantic_cell_projection_in(value, None) }\n22718: \n22719: fn prepare_semantic_cell_projection_in(value: &mut CT_Tc, capture: Option<&rdocx_oxml::document::ParseCaptureWork<'_>>) -> Result<()> {\n22720:     for content in &mut value.content {\n22721:         match content {",
      "nearest_function_header": "22717: fn prepare_semantic_cell_projection(value: &mut CT_Tc) -> Result<()> { prepare_semantic_cell_projection_in(value, None) }",
      "cfg_basis": "ordinary definition/call, no local cfg(test) exclusion identified in cited extent"
    }
  ],
  "layout_story_body": [
    {
      "path": "crates/rdocx/src/document.rs",
      "line": 59458,
      "text": "    fn layout_story_body(&self, story: &StoryId) -> Result<rdocx_oxml::document::CT_Body> { self.layout_story_body_in(story, None) }",
      "nearby": "59452:             .pages\n59453:             .get(page_index)\n59454:             .map(|page| page.as_ref().clone()))\n59455:     }\n59456: \n59457:     /// Build a LayoutInput from the document's current state.\n59458:     fn layout_story_body(&self, story: &StoryId) -> Result<rdocx_oxml::document::CT_Body> { self.layout_story_body_in(story, None) }\n59459: \n59460:     fn layout_story_body_in(&self, story: &StoryId, capture: Option<&rdocx_oxml::document::ParseCaptureWork<'_>>) -> Result<rdocx_oxml::document::CT_Body> {\n59461:         let (sources, content, children) = self.spanned_story_sources_with_body_work(capture)?;\n59462:         let (source, owner, _) = self.story_source_owner_and_layout_in(story, false, sources, &content, &children)?;",
      "nearest_function_header": "59458: fn layout_story_body(&self, story: &StoryId) -> Result<rdocx_oxml::document::CT_Body> { self.layout_story_body_in(story, None) }",
      "cfg_basis": "ordinary definition/call, no local cfg(test) exclusion identified in cited extent"
    }
  ],
  "navigation_exclusions_for_input": [
    {
      "path": "crates/rdocx/src/field.rs",
      "line": 3111,
      "text": "    pub(crate) fn navigation_exclusions_for_input(",
      "nearby": "3105:     // Admission makes an evaluator refusal of a converted simple owner\n3106:     // unreachable from input, so the commit guard needs this refusal seam.\n3107:     static FORCE_TOC_KEEP_STORED: std::cell::Cell<bool> = const { std::cell::Cell::new(false) };\n3108: }\n3109: \n3110: impl Document {\n3111:     pub(crate) fn navigation_exclusions_for_input(\n3112:         &self,\n3113:         input: &rdocx_layout::LayoutInput,\n3114:     ) -> Result<Option<Arc<rdocx_layout::WordSequenceSnapshot>>> { self.navigation_exclusions_for_input_in(input, None) }\n3115: ",
      "nearest_function_header": "3111: pub(crate) fn navigation_exclusions_for_input(",
      "cfg_basis": "ordinary definition/call, no local cfg(test) exclusion identified in cited extent"
    }
  ],
  "parsed_physical_field_paragraph": [
    {
      "path": "crates/rdocx/src/field.rs",
      "line": 26522,
      "text": "fn parsed_physical_field_paragraph(xml: &[u8]) -> Result<CT_P> {",
      "nearby": "26516:     end: usize,\n26517:     general_context: bool,\n26518:     original: CT_P,\n26519:     paragraph: CT_P,\n26520: }\n26521: \n26522: fn parsed_physical_field_paragraph(xml: &[u8]) -> Result<CT_P> {\n26523:     parsed_physical_field_paragraph_in(xml, None)\n26524: }\n26525: \n26526: fn parsed_physical_field_paragraph_in(xml: &[u8], capture: Option<&ParseCaptureWork<'_>>) -> Result<CT_P> {",
      "nearest_function_header": "26522: fn parsed_physical_field_paragraph(xml: &[u8]) -> Result<CT_P> {",
      "cfg_basis": "ordinary definition/call, no local cfg(test) exclusion identified in cited extent"
    }
  ],
  "paragraph_fragment_with_bindings": [
    {
      "path": "crates/rdocx/src/field.rs",
      "line": 27049,
      "text": "fn paragraph_fragment_with_bindings(",
      "nearby": "27043:             );\n27044:         }\n27045:     }\n27046:     Ok(())\n27047: }\n27048: \n27049: fn paragraph_fragment_with_bindings(\n27050:     raw: &[u8],\n27051:     start_len: usize,\n27052:     bindings: &BTreeMap<String, Vec<u8>>,\n27053: ) -> Result<Vec<u8>> {",
      "nearest_function_header": "27049: fn paragraph_fragment_with_bindings(",
      "cfg_basis": "ordinary definition/call, no local cfg(test) exclusion identified in cited extent"
    }
  ],
  "CT_Drawing::from_xml_with_prefixes": [
    {
      "path": "crates/rdocx-oxml/src/document.rs",
      "line": 21771,
      "text": "        let drawing = crate::drawing::CT_Drawing::from_xml_with_prefixes(",
      "nearby": "21765:         // control. These are unknown wrappers, never recursive typed tables.\n21766:         let mut reader = quick_xml::Reader::from_str(&drawing_source);\n21767:         assert!(matches!(\n21768:             reader.read_event().unwrap(),\n21769:             quick_xml::events::Event::Start(_)\n21770:         ));\n21771:         let drawing = crate::drawing::CT_Drawing::from_xml_with_prefixes(\n21772:             &mut reader,\n21773:             &[\"w\".into()],\n21774:             &[\"w\".into()],\n21775:         )",
      "nearest_function_header": "21756: fn fx211_anchor_opaque_table_wrappers_do_not_consume_modeled_limit() {",
      "cfg_basis": "cfg(test) enclosing tests module at16998"
    },
    {
      "path": "crates/rdocx-oxml/src/drawing.rs",
      "line": 2402,
      "text": "    pub(crate) fn from_xml_with_prefixes(",
      "nearby": "2396:         let capture = admitted.body_capture().ok_or_else(|| crate::OxmlError::InvalidValue(\"Body raw namespace accounting state unavailable\".into()))?;\n2397:         let drawing = Self::from_xml_with_prefixes_in(reader, &[], &[], None, None, Some(&capture))?;\n2398:         capture.finish()?;\n2399:         Ok(drawing)\n2400:     }\n2401: \n2402:     pub(crate) fn from_xml_with_prefixes(\n2403:         reader: &mut Reader<&[u8]>,\n2404:         prefixes: &[String],\n2405:         ancestor_prefixes: &[String],\n2406:     ) -> Result<Self> {",
      "nearest_function_header": "2402: pub(crate) fn from_xml_with_prefixes(",
      "cfg_basis": "ordinary definition/call, no local cfg(test) exclusion identified in cited extent"
    },
    {
      "path": "crates/rdocx-oxml/src/drawing.rs",
      "line": 2761,
      "text": "                CT_Drawing::from_xml_with_prefixes(&mut reader, &ancestor, &ancestor).unwrap();",
      "nearby": "2755:                 r#\"<wp:{owner}><wp:docPr id=\"1\"/><a:graphic><a:graphicData uri=\"urn:producer\"/></a:graphic></wp:{owner}>\"#\n2756:             );\n2757:             let xml = format!(\"<w:drawing>{raw}</w:drawing>\");\n2758:             let mut reader = Reader::from_str(&xml);\n2759:             reader.read_event().unwrap();\n2760:             let drawing =\n2761:                 CT_Drawing::from_xml_with_prefixes(&mut reader, &ancestor, &ancestor).unwrap();\n2762:             let retained = drawing\n2763:                 .inline\n2764:                 .as_ref()\n2765:                 .and_then(|owner| owner.raw_xml.as_ref())",
      "nearest_function_header": "2746: fn fx211_imported_drawing_retains_only_lost_wrapper_bindings() {",
      "cfg_basis": "cfg(test) enclosing tests module at2697"
    },
    {
      "path": "crates/rdocx-oxml/src/drawing.rs",
      "line": 2798,
      "text": "            let drawing = CT_Drawing::from_xml_with_prefixes(&mut reader, &scope, &parent).unwrap();",
      "nearby": "2792:             ];\n2793:             let mut reader = Reader::from_str(&xml);\n2794:             let Event::Start(start) = reader.read_event().unwrap() else {\n2795:                 unreachable!()\n2796:             };\n2797:             let scope = crate::numbering::word_prefixes_at(&start, &parent).unwrap();\n2798:             let drawing = CT_Drawing::from_xml_with_prefixes(&mut reader, &scope, &parent).unwrap();\n2799:             let retained = drawing\n2800:                 .inline\n2801:                 .as_ref()\n2802:                 .and_then(|owner| owner.raw_xml.as_ref())",
      "nearest_function_header": "2746: fn fx211_imported_drawing_retains_only_lost_wrapper_bindings() {",
      "cfg_basis": "cfg(test) enclosing tests module at2697"
    },
    {
      "path": "crates/rdocx-oxml/src/drawing.rs",
      "line": 2896,
      "text": "        CT_Drawing::from_xml_with_prefixes(&mut reader, &prefixes, &[]).unwrap()",
      "nearby": "2890:                     break crate::numbering::word_prefixes_at(e, &[]).unwrap();\n2891:                 }\n2892:                 _ => {}\n2893:             }\n2894:             buf.clear();\n2895:         };\n2896:         CT_Drawing::from_xml_with_prefixes(&mut reader, &prefixes, &[]).unwrap()\n2897:     }\n2898: \n2899:     fn parse_inline_direct(xml: &str) -> CT_Inline {\n2900:         let mut reader = NsReader::from_str(xml);",
      "nearest_function_header": "2870: fn parse_drawing(xml: &str) -> CT_Drawing {",
      "cfg_basis": "cfg(test) enclosing tests module at2697"
    },
    {
      "path": "crates/rdocx-oxml/src/drawing.rs",
      "line": 3272,
      "text": "            let direct = CT_Drawing::from_xml_with_prefixes(&mut reader, &prefixes, &[]).unwrap();",
      "nearby": "3266:             let mut reader = Reader::from_str(&raw);\n3267:             let mut buffer = Vec::new();\n3268:             let Event::Start(root) = reader.read_event_into(&mut buffer).unwrap() else {\n3269:                 unreachable!()\n3270:             };\n3271:             let prefixes = crate::numbering::word_prefixes_at(&root, &[]).unwrap();\n3272:             let direct = CT_Drawing::from_xml_with_prefixes(&mut reader, &prefixes, &[]).unwrap();\n3273:             let alternate = format!(\n3274:                 r#\"<mc:AlternateContent xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\"><mc:Choice Requires=\"wps\">{raw}</mc:Choice><mc:Fallback><w:r xmlns:w=\"{}\"><w:t>UNSELECTED</w:t></w:r></mc:Fallback></mc:AlternateContent>\"#,\n3275:                 crate::namespace::W_NS\n3276:             );",
      "nearest_function_header": "3249: fn direct_and_selected_drawing_sources_preserve_field_and_literal_whitespace() {",
      "cfg_basis": "cfg(test) enclosing tests module at2697"
    }
  ],
  "CT_Ruby::from_raw": [
    {
      "path": "crates/rdocx-oxml/src/document.rs",
      "line": 25386,
      "text": "            crate::ruby::CT_Ruby::from_raw(ruby.as_bytes(), &[])",
      "nearby": "25380:         let runs = \"<w:r><x:opaque/></w:r>\".repeat(200);\n25381:         let ruby = format!(\n25382:             \"<w:ruby xmlns:w=\\\"{word}\\\" xmlns:x=\\\"{uri}\\\"><w:rubyPr>BAD</w:rubyPr><w:rt>{runs}</w:rt><w:rubyBase><w:r><w:t>base</w:t></w:r></w:rubyBase></w:ruby>\"\n25383:         );\n25384:         crate::text::PARSED_RUN_CONSTRUCTIONS.set(0);\n25385:         assert!(\n25386:             crate::ruby::CT_Ruby::from_raw(ruby.as_bytes(), &[])\n25387:                 .unwrap()\n25388:                 .is_none()\n25389:         );\n25390:         assert_eq!(",
      "nearest_function_header": "25377: fn original_capture_ruby_early_raw_action_skips_unconstructed_run_records() {",
      "cfg_basis": "cfg(test) enclosing tests module at16998"
    },
    {
      "path": "crates/rdocx-oxml/src/document.rs",
      "line": 25421,
      "text": "            crate::ruby::CT_Ruby::from_raw(ruby.as_bytes(), &[])",
      "nearby": "25415:         let tail = \"<w:r><x:opaque/></w:r>\".repeat(200);\n25416:         let ruby = format!(\n25417:             \"<w:ruby xmlns:w=\\\"{word}\\\" xmlns:x=\\\"{uri}\\\"><w:rt><w:r><w:t>prefix</w:t></w:r></w:rt><w:rubyPr>BAD</w:rubyPr><w:rubyBase>{tail}</w:rubyBase></w:ruby>\"\n25418:         );\n25419:         crate::text::PARSED_RUN_CONSTRUCTIONS.set(0);\n25420:         assert!(\n25421:             crate::ruby::CT_Ruby::from_raw(ruby.as_bytes(), &[])\n25422:                 .unwrap()\n25423:                 .is_none()\n25424:         );\n25425:         assert_eq!(crate::text::PARSED_RUN_CONSTRUCTIONS.get(), 1);",
      "nearest_function_header": "25412: fn original_capture_ruby_late_rejection_stops_only_future_constructors() {",
      "cfg_basis": "cfg(test) enclosing tests module at16998"
    },
    {
      "path": "crates/rdocx-oxml/src/document.rs",
      "line": 25433,
      "text": "        assert!(crate::ruby::CT_Ruby::from_raw(earlier_error.as_bytes(), &[]).is_err());",
      "nearby": "25427:             \"<w:document xmlns:w=\\\"{word}\\\"><w:body><w:p>{ruby}</w:p></w:body></w:document>\"\n25428:         );\n25429:         super::CT_Document::from_xml(source.as_bytes()).unwrap();\n25430:         let typed = source.replace(\"<w:rubyPr>BAD</w:rubyPr>\", \"<w:rubyPr/>\");\n25431:         assert!(super::admit_word_xml(typed.as_bytes(), &[], None).is_err());\n25432:         let earlier_error = ruby.replace(\"<w:t>prefix</w:t>\", \"<w:commentReference w:id=\\\"bad\\\"/>\");\n25433:         assert!(crate::ruby::CT_Ruby::from_raw(earlier_error.as_bytes(), &[]).is_err());\n25434:         let outer = format!(\n25435:             \"<w:sdt xmlns:w=\\\"{word}\\\"><w:sdtContent><w:p>{earlier_error}</w:p></w:sdtContent></w:sdt>\"\n25436:         );\n25437:         let admitted = super::admit_word_source(",
      "nearest_function_header": "25412: fn original_capture_ruby_late_rejection_stops_only_future_constructors() {",
      "cfg_basis": "cfg(test) enclosing tests module at16998"
    },
    {
      "path": "crates/rdocx-oxml/src/document.rs",
      "line": 25465,
      "text": "                crate::ruby::CT_Ruby::from_raw(ruby.as_bytes(), &[])",
      "nearby": "25459:         ] {\n25460:             let ruby = format!(\n25461:                 r#\"<w:ruby xmlns:w=\"{word}\" xmlns:x=\"{uri}\"><w:rt>{prefix}</w:rt><w:rubyPr>BAD</w:rubyPr><w:rubyBase>{tail}</w:rubyBase></w:ruby>\"#\n25462:             );\n25463:             crate::text::PARSED_RUN_CONSTRUCTIONS.set(0);\n25464:             assert!(\n25465:                 crate::ruby::CT_Ruby::from_raw(ruby.as_bytes(), &[])\n25466:                     .unwrap()\n25467:                     .is_none()\n25468:             );\n25469:             let reached = crate::text::PARSED_RUN_CONSTRUCTIONS.get();",
      "nearest_function_header": "25451: fn original_capture_ruby_all_reached_runs_keep_late_none_boundary() {",
      "cfg_basis": "cfg(test) enclosing tests module at16998"
    },
    {
      "path": "crates/rdocx-oxml/src/document.rs",
      "line": 25513,
      "text": "                crate::ruby::CT_Ruby::from_raw(ruby.as_bytes(), &[])",
      "nearby": "25507:         ] {\n25508:             let ruby = format!(\n25509:                 r#\"<w:ruby xmlns:w=\"{word}\" xmlns:x=\"{uri}\"><w:rubyPr>{property}BAD</w:rubyPr><w:rubyBase>{tail}</w:rubyBase></w:ruby>\"#\n25510:             );\n25511:             crate::text::PARSED_RUN_CONSTRUCTIONS.set(0);\n25512:             assert!(\n25513:                 crate::ruby::CT_Ruby::from_raw(ruby.as_bytes(), &[])\n25514:                     .unwrap()\n25515:                     .is_none()\n25516:             );\n25517:             assert_eq!(",
      "nearest_function_header": "25498: fn original_capture_ruby_started_properties_keep_late_none_boundary() {",
      "cfg_basis": "cfg(test) enclosing tests module at16998"
    },
    {
      "path": "crates/rdocx-oxml/src/document.rs",
      "line": 25564,
      "text": "                    crate::ruby::CT_Ruby::from_raw(ruby.as_bytes(), &[])",
      "nearby": "25558:                 if aliased {\n25559:                     ruby = ruby.replace(\"w:\", \"q:\").replace(\"xmlns:w=\", \"xmlns:q=\");\n25560:                     ruby = ruby.replacen(\"<q:ruby \", \"<q:ruby xmlns:w=\\\"urn:foreign\\\" \", 1);\n25561:                 }\n25562:                 crate::text::PARSED_RUN_CONSTRUCTIONS.set(0);\n25563:                 assert!(\n25564:                     crate::ruby::CT_Ruby::from_raw(ruby.as_bytes(), &[])\n25565:                         .unwrap()\n25566:                         .is_none()\n25567:                 );\n25568:                 assert_eq!(crate::text::PARSED_RUN_CONSTRUCTIONS.get(), 0);",
      "nearest_function_header": "25546: fn original_capture_ruby_captured_root_prefix_defers_completion_until_success() {",
      "cfg_basis": "cfg(test) enclosing tests module at16998"
    },
    {
      "path": "crates/rdocx-oxml/src/document.rs",
      "line": 25600,
      "text": "        assert!(crate::ruby::CT_Ruby::from_raw(&ruby, &[]).is_err());",
      "nearby": "25594:             r#\"<w:ruby xmlns:w=\"{word}\"><w:rubyPr><w:hps w:val=\"10\"></w:hps><w:lid w:val=\"\"#\n25595:         )\n25596:         .into_bytes();\n25597:         ruby.push(0xff);\n25598:         ruby.extend_from_slice(b\"\\\"><w:r><w:commentReference w:id=\\\"bad\\\"/></w:r></w:lid>BAD</w:rubyPr><w:rubyBase><w:r/></w:rubyBase></w:ruby>\");\n25599:         crate::text::PARSED_RUN_CONSTRUCTIONS.set(0);\n25600:         assert!(crate::ruby::CT_Ruby::from_raw(&ruby, &[]).is_err());\n25601:         assert_eq!(crate::text::PARSED_RUN_CONSTRUCTIONS.get(), 0);\n25602:         let mut source = format!(r#\"<w:sdt xmlns:w=\"{word}\"><w:sdtContent><w:p>\"#).into_bytes();\n25603:         source.extend_from_slice(&ruby);\n25604:         source.extend_from_slice(b\"</w:p></w:sdtContent></w:sdt>\");",
      "nearest_function_header": "25591: fn original_capture_ruby_started_property_error_precedes_later_none() {",
      "cfg_basis": "cfg(test) enclosing tests module at16998"
    },
    {
      "path": "crates/rdocx-oxml/src/document.rs",
      "line": 25626,
      "text": "            assert!(crate::ruby::CT_Ruby::from_raw(ruby.as_bytes(), &[]).is_err());",
      "nearby": "25620:         let word = crate::namespace::W_NS;\n25621:         let value = \"a\".repeat(64 * 1024);\n25622:         for suffix in [\"<w:opaque></w:wrong>\", \"<w:opaque></w:lid>\"] {\n25623:             let ruby =\n25624:                 format!(r#\"<w:ruby xmlns:w=\"{word}\"><w:rubyPr><w:lid w:val=\"{value}\">{suffix}\"#);\n25625:             crate::ruby::RUBY_PROPERTY_READS.set(0);\n25626:             assert!(crate::ruby::CT_Ruby::from_raw(ruby.as_bytes(), &[]).is_err());\n25627:             assert_eq!(\n25628:                 crate::ruby::RUBY_PROPERTY_READS.get(),\n25629:                 0,\n25630:                 \"actual capture fails before scalar allocation\"",
      "nearest_function_header": "25619: fn original_capture_ruby_failed_started_capture_never_decodes_large_scalar() {",
      "cfg_basis": "cfg(test) enclosing tests module at16998"
    },
    {
      "path": "crates/rdocx-oxml/src/document.rs",
      "line": 25654,
      "text": "                crate::ruby::CT_Ruby::from_raw(ruby.as_bytes(), &[])",
      "nearby": "25648:             let ruby = format!(\n25649:                 r#\"<w:ruby xmlns:w=\"{word}\"><w:rubyPr><w:lid w:val=\"{value}\"><w:opaque xmlns:w=\"urn:foreign\">{closing}\"#\n25650:             );\n25651:             crate::ruby::RUBY_PROPERTY_READS.set(0);\n25652:             crate::ruby::RUBY_PROPERTY_LANGUAGE_BYTES.set(0);\n25653:             assert!(\n25654:                 crate::ruby::CT_Ruby::from_raw(ruby.as_bytes(), &[])\n25655:                     .unwrap()\n25656:                     .is_none(),\n25657:                 \"EOF capture is intentionally permissive and missing base is None\"\n25658:             );",
      "nearest_function_header": "25644: fn original_capture_ruby_eof_capture_keeps_actual_scalar_and_opening_context() {",
      "cfg_basis": "cfg(test) enclosing tests module at16998"
    },
    {
      "path": "crates/rdocx-oxml/src/document.rs",
      "line": 25723,
      "text": "                crate::ruby::CT_Ruby::from_raw(ruby.as_bytes(), &[])",
      "nearby": "25717:         ] {\n25718:             let ruby = format!(\n25719:                 r#\"<w:ruby xmlns:w=\"{word}\" xmlns:x=\"{uri}\"><w:rt><w:r><w:t>prefix</w:t></w:r></w:rt><w:rubyPr>{property}BAD</w:rubyPr><w:rubyBase>{tail}</w:rubyBase></w:ruby>\"#\n25720:             );\n25721:             crate::text::PARSED_RUN_CONSTRUCTIONS.set(0);\n25722:             assert!(\n25723:                 crate::ruby::CT_Ruby::from_raw(ruby.as_bytes(), &[])\n25724:                     .unwrap()\n25725:                     .is_none()\n25726:             );\n25727:             assert_eq!(crate::text::PARSED_RUN_CONSTRUCTIONS.get(), 1);",
      "nearest_function_header": "25706: fn original_capture_ruby_empty_raw_properties_defer_only_completion() {",
      "cfg_basis": "cfg(test) enclosing tests module at16998"
    },
    {
      "path": "crates/rdocx-oxml/src/document.rs",
      "line": 25755,
      "text": "            assert!(crate::ruby::CT_Ruby::from_raw(&earlier_error, &[]).is_err());",
      "nearby": "25749:                 .into_bytes();\n25750:             let offset = earlier_error\n25751:                 .windows(7)\n25752:                 .position(|bytes| bytes == b\"INVALID\")\n25753:                 .unwrap();\n25754:             earlier_error.splice(offset..offset + 7, [0xff]);\n25755:             assert!(crate::ruby::CT_Ruby::from_raw(&earlier_error, &[]).is_err());\n25756:             let mut outer = format!(r#\"<w:sdt xmlns:w=\"{word}\"><w:sdtContent><w:p>\"#).into_bytes();\n25757:             outer.extend_from_slice(&earlier_error);\n25758:             outer.extend_from_slice(b\"</w:p></w:sdtContent></w:sdt>\");\n25759:             let admitted = super::admit_word_source(",
      "nearest_function_header": "25706: fn original_capture_ruby_empty_raw_properties_defer_only_completion() {",
      "cfg_basis": "cfg(test) enclosing tests module at16998"
    },
    {
      "path": "crates/rdocx-oxml/src/document.rs",
      "line": 25787,
      "text": "            crate::ruby::CT_Ruby::from_raw(&ruby, &[])",
      "nearby": "25781:         .into_bytes();\n25782:         ruby.push(0xff);\n25783:         ruby.extend_from_slice(\n25784:             b\"\\\"/></w:rubyPr><w:rt><w:r/></w:rt><w:rubyBase><w:r/></w:rubyBase></w:ruby>\",\n25785:         );\n25786:         assert!(\n25787:             crate::ruby::CT_Ruby::from_raw(&ruby, &[])\n25788:                 .unwrap()\n25789:                 .is_none()\n25790:         );\n25791:         let mut outer = format!(r#\"<w:sdt xmlns:w=\"{word}\"><w:sdtContent><w:p>\"#).into_bytes();",
      "nearest_function_header": "25776: fn original_capture_ruby_unknown_property_prefix_cannot_promote_later_error() {",
      "cfg_basis": "cfg(test) enclosing tests module at16998"
    },
    {
      "path": "crates/rdocx-oxml/src/document.rs",
      "line": 25826,
      "text": "                crate::ruby::CT_Ruby::from_raw(ruby.as_bytes(), &[])",
      "nearby": "25820:         ] {\n25821:             let ruby = format!(\n25822:                 r#\"<w:ruby xmlns:w=\"{word}\" xmlns:x=\"{uri}\"><w:rt><w:r><w:t>prefix</w:t></w:r></w:rt><w:rubyPr>{property}BAD</w:rubyPr><w:rubyBase>{tail}</w:rubyBase></w:ruby>\"#\n25823:             );\n25824:             crate::text::PARSED_RUN_CONSTRUCTIONS.set(0);\n25825:             assert!(\n25826:                 crate::ruby::CT_Ruby::from_raw(ruby.as_bytes(), &[])\n25827:                     .unwrap()\n25828:                     .is_none()\n25829:             );\n25830:             assert_eq!(crate::text::PARSED_RUN_CONSTRUCTIONS.get(), 1);",
      "nearest_function_header": "25808: fn original_capture_ruby_property_prefix_keeps_late_none_boundary() {",
      "cfg_basis": "cfg(test) enclosing tests module at16998"
    },
    {
      "path": "crates/rdocx-oxml/src/document.rs",
      "line": 25851,
      "text": "            assert!(crate::ruby::CT_Ruby::from_raw(earlier_error.as_bytes(), &[]).is_err());",
      "nearby": "25845:                 );\n25846:             }\n25847:             let typed = source.replace(\"BAD</w:rubyPr>\", \"</w:rubyPr>\");\n25848:             assert!(super::admit_word_xml(typed.as_bytes(), &[], None).is_err());\n25849:             let earlier_error =\n25850:                 ruby.replace(\"<w:t>prefix</w:t>\", r#\"<w:commentReference w:id=\"bad\"/>\"#);\n25851:             assert!(crate::ruby::CT_Ruby::from_raw(earlier_error.as_bytes(), &[]).is_err());\n25852:             let outer = format!(\n25853:                 r#\"<w:sdt xmlns:w=\"{word}\"><w:sdtContent><w:p>{earlier_error}</w:p></w:sdtContent></w:sdt>\"#\n25854:             );\n25855:             let admitted = super::admit_word_source(",
      "nearest_function_header": "25808: fn original_capture_ruby_property_prefix_keeps_late_none_boundary() {",
      "cfg_basis": "cfg(test) enclosing tests module at16998"
    },
    {
      "path": "crates/rdocx-oxml/src/document.rs",
      "line": 25886,
      "text": "                crate::ruby::CT_Ruby::from_raw(ruby.as_bytes(), &[])",
      "nearby": "25880:         ] {\n25881:             let ruby = format!(\n25882:                 r#\"<w:ruby xmlns:w=\"{word}\" xmlns:x=\"{uri}\"><w:rt><w:r><w:rPr>{bold}</w:rPr><w:t>prefix</w:t></w:r></w:rt><w:rubyPr>BAD</w:rubyPr><w:rubyBase>{tail}</w:rubyBase></w:ruby>\"#\n25883:             );\n25884:             crate::text::PARSED_RUN_CONSTRUCTIONS.set(0);\n25885:             assert!(\n25886:                 crate::ruby::CT_Ruby::from_raw(ruby.as_bytes(), &[])\n25887:                     .unwrap()\n25888:                     .is_none()\n25889:             );\n25890:             assert_eq!(crate::text::PARSED_RUN_CONSTRUCTIONS.get(), 1);",
      "nearest_function_header": "25871: fn original_capture_ruby_proved_bold_prefix_keeps_late_none_boundary() {",
      "cfg_basis": "cfg(test) enclosing tests module at16998"
    },
    {
      "path": "crates/rdocx-oxml/src/document.rs",
      "line": 25898,
      "text": "            assert!(crate::ruby::CT_Ruby::from_raw(earlier_error.as_bytes(), &[]).is_err());",
      "nearby": "25892:                 r#\"<w:document xmlns:w=\"{word}\"><w:body><w:p>{ruby}</w:p></w:body></w:document>\"#\n25893:             );\n25894:             outcomes.push(super::CT_Document::from_xml(source.as_bytes()).is_ok());\n25895:             let typed = source.replace(\"<w:rubyPr>BAD</w:rubyPr>\", \"<w:rubyPr/>\");\n25896:             assert!(super::admit_word_xml(typed.as_bytes(), &[], None).is_err());\n25897:             let earlier_error = ruby.replace(\"</w:rPr>\", r#\"<w:sz w:val=\"bad\"/></w:rPr>\"#);\n25898:             assert!(crate::ruby::CT_Ruby::from_raw(earlier_error.as_bytes(), &[]).is_err());\n25899:             let outer = format!(\n25900:                 r#\"<w:sdt xmlns:w=\"{word}\"><w:sdtContent><w:p>{earlier_error}</w:p></w:sdtContent></w:sdt>\"#\n25901:             );\n25902:             let admitted = super::admit_word_source(",
      "nearest_function_header": "25871: fn original_capture_ruby_proved_bold_prefix_keeps_late_none_boundary() {",
      "cfg_basis": "cfg(test) enclosing tests module at16998"
    },
    {
      "path": "crates/rdocx-oxml/src/document.rs",
      "line": 25928,
      "text": "                crate::ruby::CT_Ruby::from_raw(ruby.as_bytes(), &[])",
      "nearby": "25922:         for first in [\"<w:rt x:keep=\\\"1\\\">\", \"<w:rt><x:opaque/>\"] {\n25923:             let ruby = format!(\n25924:                 \"<w:ruby xmlns:w=\\\"{word}\\\" xmlns:x=\\\"{uri}\\\">{first}<w:r><w:commentReference w:id=\\\"bad\\\"/></w:r></w:rt><w:rubyPr>BAD</w:rubyPr><w:rubyBase><w:r/></w:rubyBase></w:ruby>\"\n25925:             );\n25926:             crate::text::PARSED_RUN_CONSTRUCTIONS.set(0);\n25927:             assert!(\n25928:                 crate::ruby::CT_Ruby::from_raw(ruby.as_bytes(), &[])\n25929:                     .unwrap()\n25930:                     .is_none()\n25931:             );\n25932:             assert_eq!(crate::text::PARSED_RUN_CONSTRUCTIONS.get(), 0);",
      "nearest_function_header": "25919: fn original_capture_ruby_early_none_cannot_promote_unexecuted_run_error() {",
      "cfg_basis": "cfg(test) enclosing tests module at16998"
    },
    {
      "path": "crates/rdocx-oxml/src/document.rs",
      "line": 25969,
      "text": "            let ordinary = crate::ruby::CT_Ruby::from_raw(ruby.as_bytes(), &[]).unwrap();",
      "nearby": "25963:         let runs = \"<w:r><x:opaque/></w:r>\".repeat(200);\n25964:         for (properties, late, raw) in [(\"\", \"\", false), (\"\", \"<w:rubyPr>BAD</w:rubyPr>\", true)] {\n25965:             let ruby = format!(\n25966:                 \"<w:ruby xmlns:w=\\\"{word}\\\" xmlns:x=\\\"{uri}\\\"><w:rubyPr>{properties}</w:rubyPr><w:rt>{runs}</w:rt><w:rubyBase><w:r><w:t>base</w:t></w:r></w:rubyBase>{late}</w:ruby>\"\n25967:             );\n25968:             crate::text::PARSED_RUN_CONSTRUCTIONS.set(0);\n25969:             let ordinary = crate::ruby::CT_Ruby::from_raw(ruby.as_bytes(), &[]).unwrap();\n25970:             assert_eq!(ordinary.is_none(), raw);\n25971:             assert_eq!(crate::text::PARSED_RUN_CONSTRUCTIONS.get(), 201);\n25972:             let source = format!(\n25973:                 \"<w:document xmlns:w=\\\"{word}\\\"><w:body><w:p>{ruby}</w:p></w:body></w:document>\"",
      "nearest_function_header": "25960: fn original_capture_ruby_late_raw_preserves_prior_run_work() {",
      "cfg_basis": "cfg(test) enclosing tests module at16998"
    },
    {
      "path": "crates/rdocx-oxml/src/document.rs",
      "line": 37782,
      "text": "                crate::ruby::CT_Ruby::from_raw(ruby.as_bytes(), &[])",
      "nearby": "37776:             r#\"<w:b/><w:b xmlns:x=\"urn:kept\" x:flag=\"kept\"/>\"#,\n37777:         ] {\n37778:             let ruby = format!(\n37779:                 r#\"<w:ruby xmlns:w=\"{word}\"><w:rt><w:r><w:rPr>{bold}</w:rPr><w:t>prefix</w:t></w:r></w:rt><w:rubyPr>BAD</w:rubyPr><w:rubyBase><w:r><w:rPr><w:sz w:val=\"bad\"/></w:rPr></w:r></w:rubyBase></w:ruby>\"#\n37780:             );\n37781:             assert!(\n37782:                 crate::ruby::CT_Ruby::from_raw(ruby.as_bytes(), &[])\n37783:                     .unwrap()\n37784:                     .is_none()\n37785:             );\n37786:             let document = format!(",
      "nearest_function_header": "37772: fn fx395_retained_bold_keeps_actual_late_ruby_none_boundary() {",
      "cfg_basis": "cfg(test) enclosing tests module at16998"
    },
    {
      "path": "crates/rdocx-oxml/src/document.rs",
      "line": 37860,
      "text": "            crate::ruby::CT_Ruby::from_raw(shadow.as_bytes(), &[])",
      "nearby": "37854:             );\n37855:         }\n37856:         let shadow = format!(\n37857:             r#\"<w:ruby xmlns:w=\"{word}\"><w:rt><w:r><w:rPr xmlns:mc=\"{mc}\"><w:b xmlns:mc=\"urn:foreign\" mc:Ignorable=\"&oops;\"/></w:rPr><w:t>D</w:t></w:r></w:rt><w:rubyPr>BAD</w:rubyPr><w:rubyBase><w:r><w:rPr><w:sz w:val=\"bad\"/></w:rPr></w:r></w:rubyBase></w:ruby>\"#\n37858:         );\n37859:         assert!(\n37860:             crate::ruby::CT_Ruby::from_raw(shadow.as_bytes(), &[])\n37861:                 .unwrap()\n37862:                 .is_none()\n37863:         );\n37864:         let document = format!(",
      "nearest_function_header": "37807: fn fx395_borrowed_property_preflight_keeps_actual_errors_and_local_shadows() {",
      "cfg_basis": "cfg(test) enclosing tests module at16998"
    },
    {
      "path": "crates/rdocx-oxml/src/ruby.rs",
      "line": 160,
      "text": "    fn from_raw(raw: &[u8], word_prefixes: &[String]) -> Result<Option<Self>> {",
      "nearby": "154: \n155: impl CT_RubyPr {\n156:     /// Parse `w:rubyPr` from its captured source.\n157:     ///\n158:     /// `None` reports non-whitespace character data this model cannot write\n159:     /// back exactly, so the whole annotation stays raw.\n160:     fn from_raw(raw: &[u8], word_prefixes: &[String]) -> Result<Option<Self>> {\n161:         let mut reader = Reader::from_reader(raw);\n162:         reader.config_mut().trim_text(false);\n163:         let mut properties = CT_RubyPr::default();\n164:         let mut word_prefixes = word_prefixes.to_vec();",
      "nearest_function_header": "160: fn from_raw(raw: &[u8], word_prefixes: &[String]) -> Result<Option<Self>> {",
      "cfg_basis": "ordinary definition/call, no local cfg(test) exclusion identified in cited extent"
    },
    {
      "path": "crates/rdocx-oxml/src/ruby.rs",
      "line": 419,
      "text": "    pub(crate) fn from_raw(",
      "nearby": "413:     ///\n414:     /// Returns the annotation, with `base_start` and `base_end` left at zero\n415:     /// for the owning paragraph to fill, together with the base runs the\n416:     /// paragraph splices into its own run list. `None` means the source\n417:     /// carries something this model cannot write back exactly, so the caller\n418:     /// keeps the raw subtree instead.\n419:     pub(crate) fn from_raw(\n420:         raw: &[u8],\n421:         word_prefixes: &[String],\n422:     ) -> Result<Option<(Self, Vec<CT_R>)>> {\n423:         Self::from_raw_with_texts(raw, word_prefixes, None, None, None)",
      "nearest_function_header": "419: pub(crate) fn from_raw(",
      "cfg_basis": "ordinary definition/call, no local cfg(test) exclusion identified in cited extent"
    },
    {
      "path": "crates/rdocx-oxml/src/ruby.rs",
      "line": 787,
      "text": "        CT_Ruby::from_raw(source.as_bytes(), &[\"w\".to_owned()]).unwrap()",
      "nearby": "781: mod tests {\n782:     use super::*;\n783:     use crate::namespace::W_NS;\n784: \n785:     fn parse(inner: &str) -> Option<(CT_Ruby, Vec<CT_R>)> {\n786:         let source = format!(r#\"<w:ruby xmlns:w=\"{W_NS}\">{inner}</w:ruby>\"#);\n787:         CT_Ruby::from_raw(source.as_bytes(), &[\"w\".to_owned()]).unwrap()\n788:     }\n789: \n790:     #[test]\n791:     fn a_full_ruby_parses_its_properties_its_phonetic_runs_and_its_base_runs() {",
      "nearest_function_header": "785: fn parse(inner: &str) -> Option<(CT_Ruby, Vec<CT_R>)> {",
      "cfg_basis": "cfg(test) enclosing tests module at781"
    },
    {
      "path": "crates/rdocx-oxml/src/ruby.rs",
      "line": 822,
      "text": "        let (ruby, base) = CT_Ruby::from_raw(source.as_bytes(), &[])",
      "nearby": "816:             concat!(\n817:                 r#\"<q:ruby xmlns:q=\"{ns}\"><q:rt><q:r><q:t>\u3088\u307f</q:t></q:r></q:rt>\"#,\n818:                 r#\"<q:rubyBase><q:r><q:t>\u8aad</q:t></q:r></q:rubyBase></q:ruby>\"#,\n819:             ),\n820:             ns = W_NS\n821:         );\n822:         let (ruby, base) = CT_Ruby::from_raw(source.as_bytes(), &[])\n823:             .unwrap()\n824:             .expect(\"an aliased ruby is modelled\");\n825:         assert_eq!(ruby.ruby_text[0].text(), \"\u3088\u307f\");\n826:         assert_eq!(base[0].text(), \"\u8aad\");",
      "nearest_function_header": "814: fn a_prefix_aliased_ruby_reads_through_its_own_alias() {",
      "cfg_basis": "cfg(test) enclosing tests module at781"
    }
  ],
  "CT_R::from_xml_with_prefixes": [
    {
      "path": "crates/rdocx-oxml/src/text.rs",
      "line": 11049,
      "text": "    pub(crate) fn from_xml_with_prefixes(",
      "nearby": "11043:                 Event::Eof => return Err(OxmlError::MissingElement(\"w:r root\".into())),\n11044:                 _ => {}\n11045:             }\n11046:         }\n11047:     }\n11048: \n11049:     pub(crate) fn from_xml_with_prefixes(\n11050:         reader: &mut Reader<&[u8]>,\n11051:         word_prefixes: &[String],\n11052:     ) -> Result<Self> {\n11053:         Self::from_xml_with_prefixes_and_root(reader, word_prefixes, None, None)",
      "nearest_function_header": "11049: pub(crate) fn from_xml_with_prefixes(",
      "cfg_basis": "ordinary definition/call, no local cfg(test) exclusion identified in cited extent"
    }
  ],
  "CT_R::from_xml_with_prefixes_and_root": [
    {
      "path": "crates/rdocx-oxml/src/document.rs",
      "line": 24802,
      "text": "                CT_R::from_xml_with_prefixes_and_root(&mut reader, &scope, Some(&start), None)",
      "nearby": "24796:             let raw = format!(\"<w:r>{child}</w:r>\");\n24797:             let mut reader = quick_xml::Reader::from_reader(raw.as_bytes());\n24798:             let quick_xml::events::Event::Start(start) = reader.read_event().unwrap() else {\n24799:                 panic!(\"run\")\n24800:             };\n24801:             let run =\n24802:                 CT_R::from_xml_with_prefixes_and_root(&mut reader, &scope, Some(&start), None)\n24803:                     .unwrap();\n24804:             assert!(\n24805:                 !run.content.iter().any(|content| matches!(\n24806:                     content,",
      "nearest_function_header": "24782: fn original_capture_special_child_option_outcomes_charge_only_actual_raw_records() {",
      "cfg_basis": "cfg(test) enclosing tests module at16998"
    },
    {
      "path": "crates/rdocx-oxml/src/document.rs",
      "line": 24862,
      "text": "            let run = crate::text::CT_R::from_xml_with_prefixes_and_root(",
      "nearby": "24856:         ] {\n24857:             let raw = format!(\"<w:r>{child}</w:r>\");\n24858:             let mut reader = quick_xml::Reader::from_reader(raw.as_bytes());\n24859:             let quick_xml::events::Event::Start(start) = reader.read_event().unwrap() else {\n24860:                 panic!(\"run\")\n24861:             };\n24862:             let run = crate::text::CT_R::from_xml_with_prefixes_and_root(\n24863:                 &mut reader,\n24864:                 &scope,\n24865:                 Some(&start),\n24866:                 None,",
      "nearest_function_header": "24845: fn original_capture_comment_reference_raw_carriers_match_actual_payload_decisions() {",
      "cfg_basis": "cfg(test) enclosing tests module at16998"
    },
    {
      "path": "crates/rdocx-oxml/src/document.rs",
      "line": 24925,
      "text": "            crate::text::CT_R::from_xml_with_prefixes_and_root(",
      "nearby": "24919:         let comment = r#\"<w:r><w:commentReference w:id=\"q\"/></w:r>\"#;\n24920:         let mut reader = quick_xml::Reader::from_reader(comment.as_bytes());\n24921:         let quick_xml::events::Event::Start(start) = reader.read_event().unwrap() else {\n24922:             panic!(\"run\")\n24923:         };\n24924:         assert!(\n24925:             crate::text::CT_R::from_xml_with_prefixes_and_root(\n24926:                 &mut reader,\n24927:                 &[\"w\".to_owned()],\n24928:                 Some(&start),\n24929:                 None",
      "nearest_function_header": "24915: fn original_capture_run_actions_keep_strict_comment_and_permissive_note_boundaries() {",
      "cfg_basis": "cfg(test) enclosing tests module at16998"
    },
    {
      "path": "crates/rdocx-oxml/src/document.rs",
      "line": 26006,
      "text": "            CT_R::from_xml_with_prefixes_and_root(&mut reader, &scope, Some(&start), None).unwrap();",
      "nearby": "26000:         let mut reader = quick_xml::Reader::from_reader(raw.as_bytes());\n26001:         let quick_xml::events::Event::Start(start) = reader.read_event().unwrap() else {\n26002:             panic!(\"run\")\n26003:         };\n26004:         crate::text::PARSED_RUN_CONSTRUCTIONS.set(0);\n26005:         let run =\n26006:             CT_R::from_xml_with_prefixes_and_root(&mut reader, &scope, Some(&start), None).unwrap();\n26007:         assert_eq!(\n26008:             crate::text::PARSED_RUN_CONSTRUCTIONS.get(),\n26009:             1,\n26010:             \"actual inline reader never constructs Word runs\"",
      "nearest_function_header": "25985: fn original_capture_inline_drawing_opaque_word_names_are_not_model_owners() {",
      "cfg_basis": "cfg(test) enclosing tests module at16998"
    },
    {
      "path": "crates/rdocx-oxml/src/text.rs",
      "line": 11053,
      "text": "        Self::from_xml_with_prefixes_and_root(reader, word_prefixes, None, None)",
      "nearby": "11047:     }\n11048: \n11049:     pub(crate) fn from_xml_with_prefixes(\n11050:         reader: &mut Reader<&[u8]>,\n11051:         word_prefixes: &[String],\n11052:     ) -> Result<Self> {\n11053:         Self::from_xml_with_prefixes_and_root(reader, word_prefixes, None, None)\n11054:     }\n11055: \n11056:     pub(crate) fn from_xml_with_prefixes_and_root(\n11057:         reader: &mut Reader<&[u8]>,",
      "nearest_function_header": "11049: pub(crate) fn from_xml_with_prefixes(",
      "cfg_basis": "ordinary definition/call, no local cfg(test) exclusion identified in cited extent"
    },
    {
      "path": "crates/rdocx-oxml/src/text.rs",
      "line": 11056,
      "text": "    pub(crate) fn from_xml_with_prefixes_and_root(",
      "nearby": "11050:         reader: &mut Reader<&[u8]>,\n11051:         word_prefixes: &[String],\n11052:     ) -> Result<Self> {\n11053:         Self::from_xml_with_prefixes_and_root(reader, word_prefixes, None, None)\n11054:     }\n11055: \n11056:     pub(crate) fn from_xml_with_prefixes_and_root(\n11057:         reader: &mut Reader<&[u8]>,\n11058:         word_prefixes: &[String],\n11059:         root: Option<&BytesStart<'_>>,\n11060:         text_facts: Option<&mut Vec<ParsedWordText>>,",
      "nearest_function_header": "11056: pub(crate) fn from_xml_with_prefixes_and_root(",
      "cfg_basis": "ordinary definition/call, no local cfg(test) exclusion identified in cited extent"
    }
  ],
  "HeldModelInput/Node::DocPart": [
    {
      "path": "crates/rdocx-oxml/src/document.rs",
      "line": 2945,
      "text": "    DocPart,",
      "nearby": "2939:     Notes,\n2940:     Comments,\n2941:     ParagraphCollection,\n2942:     PartWrapper,\n2943:     Glossary,\n2944:     DocParts,\n2945:     DocPart,\n2946:     Body,\n2947:     Table,\n2948:     Row,\n2949:     Cell,",
      "nearest_function_header": "2908: fn finish_original_capture_owner(",
      "cfg_basis": "ordinary definition/call, no local cfg(test) exclusion identified in cited extent"
    },
    {
      "path": "crates/rdocx-oxml/src/document.rs",
      "line": 4049,
      "text": "        K::DocParts if local == b\"docPart\" => K::DocPart,",
      "nearby": "4043:             _ => named(),\n4044:         };\n4045:     };\n4046:     match parent.kind {\n4047:         K::Document if local == b\"body\" => K::Body,\n4048:         K::Glossary if local == b\"docParts\" => K::DocParts,\n4049:         K::DocParts if local == b\"docPart\" => K::DocPart,\n4050:         K::DocPart if local == b\"docPartBody\" => K::Body,\n4051:         K::Body | K::Cell => match local {\n4052:             b\"tcPr\" if !empty && matches!(parent.kind, K::Cell) => K::CellProperties,\n4053:             b\"p\" | b\"tbl\" => named(),",
      "nearest_function_header": "3872: fn constructor_child_kind(",
      "cfg_basis": "ordinary definition/call, no local cfg(test) exclusion identified in cited extent"
    },
    {
      "path": "crates/rdocx-oxml/src/document.rs",
      "line": 4050,
      "text": "        K::DocPart if local == b\"docPartBody\" => K::Body,",
      "nearby": "4044:         };\n4045:     };\n4046:     match parent.kind {\n4047:         K::Document if local == b\"body\" => K::Body,\n4048:         K::Glossary if local == b\"docParts\" => K::DocParts,\n4049:         K::DocParts if local == b\"docPart\" => K::DocPart,\n4050:         K::DocPart if local == b\"docPartBody\" => K::Body,\n4051:         K::Body | K::Cell => match local {\n4052:             b\"tcPr\" if !empty && matches!(parent.kind, K::Cell) => K::CellProperties,\n4053:             b\"p\" | b\"tbl\" => named(),\n4054:             b\"sdt\" if !empty => K::Control(if matches!(parent.kind, K::Cell) {",
      "nearest_function_header": "3872: fn constructor_child_kind(",
      "cfg_basis": "ordinary definition/call, no local cfg(test) exclusion identified in cited extent"
    },
    {
      "path": "crates/rdocx-oxml/src/document.rs",
      "line": 5990,
      "text": "    DocPart(&'a crate::glossary::CT_DocPart),",
      "nearby": "5984: const BODY_WORK_UNAVAILABLE: &str = \"Body raw namespace accounting state unavailable\";\n5985: \n5986: pub(crate) enum HeldModelInput<'a> {\n5987:     Word(WordOwner<'a>),\n5988:     Document(&'a CT_Document),\n5989:     Glossary(&'a crate::glossary::CT_GlossaryDocument),\n5990:     DocPart(&'a crate::glossary::CT_DocPart),\n5991:     Comments(&'a crate::comments::CT_Comments),\n5992:     Footnotes(&'a crate::footnotes::CT_Footnotes),\n5993:     HdrFtr(&'a crate::header_footer::CT_HdrFtr),\n5994:     Instruction(&'a [crate::text::FieldArgument], &'a [crate::text::FieldSwitch]),",
      "nearest_function_header": "5871: pub(crate) fn returned_block_inputs<'b>(",
      "cfg_basis": "ordinary definition/call, no local cfg(test) exclusion identified in cited extent"
    },
    {
      "path": "crates/rdocx-oxml/src/document.rs",
      "line": 6009,
      "text": "    DocPart(&'a crate::glossary::CT_DocPart),",
      "nearby": "6003:     Math(crate::math::MathHeldNode<'a>),\n6004:     Arguments(&'a [crate::text::FieldArgument]),\n6005:     Switches(&'a [crate::text::FieldSwitch]),\n6006:     SharedRaw(&'a std::sync::Arc<Vec<u8>>),\n6007:     Document(&'a CT_Document),\n6008:     Glossary(&'a crate::glossary::CT_GlossaryDocument),\n6009:     DocPart(&'a crate::glossary::CT_DocPart),\n6010:     Comments(&'a crate::comments::CT_Comments),\n6011:     Comment(&'a crate::comments::CT_Comment),\n6012:     Footnotes(&'a crate::footnotes::CT_Footnotes),\n6013:     Footnote(&'a crate::footnotes::CT_Footnote),",
      "nearest_function_header": "5871: pub(crate) fn returned_block_inputs<'b>(",
      "cfg_basis": "ordinary definition/call, no local cfg(test) exclusion identified in cited extent"
    },
    {
      "path": "crates/rdocx-oxml/src/document.rs",
      "line": 6065,
      "text": "            Self::DocPart(value) => (14, std::ptr::from_ref(*value) as usize),",
      "nearby": "6059:             Self::Math(node) => node.key(),\n6060:             Self::Arguments(values) => (53, values.as_ptr() as usize),\n6061:             Self::Switches(values) => (54, values.as_ptr() as usize),\n6062:             Self::SharedRaw(value) => (55, std::sync::Arc::as_ptr(value) as usize),\n6063:             Self::Document(value) => (12, std::ptr::from_ref(*value) as usize),\n6064:             Self::Glossary(value) => (13, std::ptr::from_ref(*value) as usize),\n6065:             Self::DocPart(value) => (14, std::ptr::from_ref(*value) as usize),\n6066:             Self::Comments(value) => (15, std::ptr::from_ref(*value) as usize),\n6067:             Self::Comment(value) => (16, std::ptr::from_ref(*value) as usize),\n6068:             Self::Footnotes(value) => (17, std::ptr::from_ref(*value) as usize),\n6069:             Self::Footnote(value) => (18, std::ptr::from_ref(*value) as usize),",
      "nearest_function_header": "6055: fn key(&self) -> (u16, usize) {",
      "cfg_basis": "ordinary definition/call, no local cfg(test) exclusion identified in cited extent"
    },
    {
      "path": "crates/rdocx-oxml/src/document.rs",
      "line": 6283,
      "text": "            N::DocPart(part) => part.collect_held_input(self)?,",
      "nearby": "6277:                 for (index, (_, raw)) in comment.extra_xml.iter().enumerate() { self.raw_slot(owner, 2, index, raw)?; }\n6278:                 for paragraph in &comment.paragraphs { self.enqueue(N::Word(WordOwner::Paragraph(paragraph)))?; }\n6279:             }\n6280:             N::Footnotes(notes) => { for note in &notes.footnotes { self.enqueue(N::Footnote(note))?; } }\n6281:             N::Footnote(note) => { for paragraph in &note.paragraphs { self.enqueue(N::Word(WordOwner::Paragraph(paragraph)))?; } }\n6282:             N::Glossary(glossary) => glossary.collect_held_input(self)?,\n6283:             N::DocPart(part) => part.collect_held_input(self)?,\n6284:             N::HdrFtr(part) => part.collect_held_input(self)?,\n6285:             N::Field(node) => crate::text::collect_field_held_input(node, self)?,\n6286:             N::Math(node) => crate::math::collect_held_input(node, self)?,\n6287:             N::SharedRaw(raw) => self.raw_slot(owner, 0, 0, raw.as_slice())?,",
      "nearest_function_header": "6184: fn collect(&mut self, node: HeldModelNode<'a>, owner: (u16, usize)) -> Result<()> {",
      "cfg_basis": "ordinary definition/call, no local cfg(test) exclusion identified in cited extent"
    },
    {
      "path": "crates/rdocx-oxml/src/document.rs",
      "line": 6417,
      "text": "                I::DocPart(part) => acquisition.enqueue(N::DocPart(part))?,",
      "nearby": "6411:         let mut acquisition = HeldModelAcquisition { pending: Vec::new(), owners: Default::default(), slots: Default::default(), bytes: 0 };\n6412:         for root in input {\n6413:             match root {\n6414:                 I::Word(word) => acquisition.enqueue(N::Word(*word))?,\n6415:                 I::Document(document) => acquisition.enqueue(N::Document(document))?,\n6416:                 I::Glossary(glossary) => acquisition.enqueue(N::Glossary(glossary))?,\n6417:                 I::DocPart(part) => acquisition.enqueue(N::DocPart(part))?,\n6418:                 I::Comments(comments) => acquisition.enqueue(N::Comments(comments))?,\n6419:                 I::Footnotes(notes) => acquisition.enqueue(N::Footnotes(notes))?,\n6420:                 I::HdrFtr(part) => acquisition.enqueue(N::HdrFtr(part))?,\n6421:                 I::Instruction(arguments, switches) => {",
      "nearest_function_header": "6407: pub(crate) fn acquire_model_capture(input: &[HeldModelInput<'_>]) -> Result<ParseCaptureWork<'static>> {",
      "cfg_basis": "ordinary definition/call, no local cfg(test) exclusion identified in cited extent"
    },
    {
      "path": "crates/rdocx-oxml/src/glossary.rs",
      "line": 491,
      "text": "        for part in &self.doc_parts { acquisition.enqueue(crate::document::HeldModelNode::DocPart(part))?; }",
      "nearby": "485: }\n486: \n487: impl CT_GlossaryDocument {\n488:     pub(crate) fn collect_held_input<'a>(&'a self, acquisition: &mut crate::document::HeldModelAcquisition<'a>) -> Result<()> {\n489:         let owner = (13, std::ptr::from_ref(self) as usize);\n490:         acquisition.raw_slot(owner, 0, 0, &self.raw_xml)?;\n491:         for part in &self.doc_parts { acquisition.enqueue(crate::document::HeldModelNode::DocPart(part))?; }\n492:         Ok(())\n493:     }\n494: \n495:     /// Borrow the stored incoming glossary record without serialization.",
      "nearest_function_header": "488: pub(crate) fn collect_held_input<'a>(&'a self, acquisition: &mut crate::document::HeldModelAcquisition<'a>) -> Result<()> {",
      "cfg_basis": "ordinary definition/call, no local cfg(test) exclusion identified in cited extent"
    },
    {
      "path": "crates/rdocx/src/embedded.rs",
      "line": 207,
      "text": "    DocPart,",
      "nearby": "201:     TextBoxRoot,\n202:     Body,\n203:     Footnote,\n204:     Endnote,\n205:     Comment,\n206:     DocParts,\n207:     DocPart,\n208:     DocPartBody,\n209:     CustomXml,\n210:     StructuredDocumentTag,\n211:     StructuredDocumentTagContent,",
      "nearest_function_header": null,
      "cfg_basis": "ordinary definition/call, no local cfg(test) exclusion identified in cited extent"
    },
    {
      "path": "crates/rdocx/src/embedded.rs",
      "line": 231,
      "text": "    DocPart,",
      "nearby": "225: enum ExpectedStoryChild {\n226:     Body,\n227:     Footnote,\n228:     Endnote,\n229:     Comment,\n230:     DocParts,\n231:     DocPart,\n232:     DocPartBody,\n233:     Content(StoryContentKind),\n234:     StructuredDocumentTagContent(StoryContentKind),\n235: }",
      "nearest_function_header": null,
      "cfg_basis": "ordinary definition/call, no local cfg(test) exclusion identified in cited extent"
    },
    {
      "path": "crates/rdocx/src/embedded.rs",
      "line": 2142,
      "text": "        b\"docPart\" => StoryPathKind::DocPart,",
      "nearby": "2136:         b\"glossaryDocument\" => StoryPathKind::GlossaryRoot,\n2137:         b\"body\" => StoryPathKind::Body,\n2138:         b\"footnote\" => StoryPathKind::Footnote,\n2139:         b\"endnote\" => StoryPathKind::Endnote,\n2140:         b\"comment\" => StoryPathKind::Comment,\n2141:         b\"docParts\" => StoryPathKind::DocParts,\n2142:         b\"docPart\" => StoryPathKind::DocPart,\n2143:         b\"docPartBody\" => StoryPathKind::DocPartBody,\n2144:         b\"customXml\" => StoryPathKind::CustomXml,\n2145:         b\"sdt\" => StoryPathKind::StructuredDocumentTag,\n2146:         b\"sdtContent\" => StoryPathKind::StructuredDocumentTagContent,",
      "nearest_function_header": "2123: fn story_path_kind(is_word: bool, local: &[u8], is_text_box_story_root: bool) -> StoryPathKind {",
      "cfg_basis": "ordinary definition/call, no local cfg(test) exclusion identified in cited extent"
    },
    {
      "path": "crates/rdocx/src/embedded.rs",
      "line": 2389,
      "text": "            Some(ExpectedStoryChild::DocPart)",
      "nearby": "2383:         | (ExpectedStoryChild::Endnote, StoryPathKind::Endnote)\n2384:         | (ExpectedStoryChild::Comment, StoryPathKind::Comment)\n2385:         | (ExpectedStoryChild::DocPartBody, StoryPathKind::DocPartBody) => {\n2386:             Some(ExpectedStoryChild::Content(StoryContentKind::Block))\n2387:         }\n2388:         (ExpectedStoryChild::DocParts, StoryPathKind::DocParts) => {\n2389:             Some(ExpectedStoryChild::DocPart)\n2390:         }\n2391:         (ExpectedStoryChild::DocPart, StoryPathKind::DocPart) => {\n2392:             Some(ExpectedStoryChild::DocPartBody)\n2393:         }",
      "nearest_function_header": "2376: fn next_story_expectation(",
      "cfg_basis": "ordinary definition/call, no local cfg(test) exclusion identified in cited extent"
    },
    {
      "path": "crates/rdocx/src/embedded.rs",
      "line": 2391,
      "text": "        (ExpectedStoryChild::DocPart, StoryPathKind::DocPart) => {",
      "nearby": "2385:         | (ExpectedStoryChild::DocPartBody, StoryPathKind::DocPartBody) => {\n2386:             Some(ExpectedStoryChild::Content(StoryContentKind::Block))\n2387:         }\n2388:         (ExpectedStoryChild::DocParts, StoryPathKind::DocParts) => {\n2389:             Some(ExpectedStoryChild::DocPart)\n2390:         }\n2391:         (ExpectedStoryChild::DocPart, StoryPathKind::DocPart) => {\n2392:             Some(ExpectedStoryChild::DocPartBody)\n2393:         }\n2394:         (ExpectedStoryChild::Content(content), StoryPathKind::CustomXml) => {\n2395:             Some(ExpectedStoryChild::Content(content))",
      "nearest_function_header": "2376: fn next_story_expectation(",
      "cfg_basis": "ordinary definition/call, no local cfg(test) exclusion identified in cited extent"
    },
    {
      "path": "crates/rdocx/src/field.rs",
      "line": 18662,
      "text": "    DocPart,",
      "nearby": "18656: \n18657: #[derive(Clone, Copy)]\n18658: enum TocPropertyState {\n18659:     Checkbox,\n18660:     ColorChoice,\n18661:     Date,\n18662:     DocPart,\n18663:     Fill,\n18664:     Gradient,\n18665:     Leaf,\n18666:     Light,",
      "nearest_function_header": "18624: fn fragment(&'a self, paragraph: usize) -> Option<TocHeadingFragment<'a>> {",
      "cfg_basis": "ordinary definition/call, no local cfg(test) exclusion identified in cited extent"
    },
    {
      "path": "crates/rdocx/src/field.rs",
      "line": 18732,
      "text": "        (Root, W, b\"docPartObj\" | b\"docPartList\") => Some(DocPart),",
      "nearby": "18726:             | b\"equation\"\n18727:             | b\"bibliography\",\n18728:         ) => Some(Leaf),\n18729:         (Root, W, b\"placeholder\") => Some(Placeholder),\n18730:         (Root, W, b\"comboBox\" | b\"dropDownList\") => Some(List),\n18731:         (Root, W, b\"date\") => Some(Date),\n18732:         (Root, W, b\"docPartObj\" | b\"docPartList\") => Some(DocPart),\n18733:         (Root, W, b\"rPr\") => Some(RPr),\n18734:         (\n18735:             Root,\n18736:             W14,",
      "nearest_function_header": "18683: fn toc_property_child_state(",
      "cfg_basis": "ordinary definition/call, no local cfg(test) exclusion identified in cited extent"
    },
    {
      "path": "crates/rdocx/src/field.rs",
      "line": 18752,
      "text": "        (DocPart, W, b\"docPartGallery\" | b\"docPartCategory\" | b\"docPartUnique\") => Some(Leaf),",
      "nearby": "18746:         ) => Some(Leaf),\n18747:         (Root, W14, b\"checkbox\") => Some(Checkbox),\n18748:         (Root, W15, b\"repeatingSection\") => Some(Repeated),\n18749:         (Placeholder, W, b\"docPart\") => Some(Leaf),\n18750:         (List, W, b\"listItem\") => Some(Leaf),\n18751:         (Date, W, b\"dateFormat\" | b\"lid\" | b\"storeMappedDataAs\" | b\"calendar\") => Some(Leaf),\n18752:         (DocPart, W, b\"docPartGallery\" | b\"docPartCategory\" | b\"docPartUnique\") => Some(Leaf),\n18753:         (Checkbox, W14, b\"checked\" | b\"checkedState\" | b\"uncheckedState\") => Some(Leaf),\n18754:         (Repeated, W15, b\"sectionTitle\" | b\"doNotAllowInsertDeleteSection\") => Some(Leaf),\n18755:         (\n18756:             RPr,",
      "nearest_function_header": "18683: fn toc_property_child_state(",
      "cfg_basis": "ordinary definition/call, no local cfg(test) exclusion identified in cited extent"
    },
    {
      "path": "crates/rdocx/src/field.rs",
      "line": 18824,
      "text": "        (Root, W14, b\"docPartList\" | b\"docPartObj\") => Some(DocPart),",
      "nearby": "18818:         (Props, W14, b\"bevelT\" | b\"bevelB\") => Some(Leaf),\n18819:         (Props, W14, b\"extrusionClr\" | b\"contourClr\") => Some(ColorChoice),\n18820:         (StyleSets, W14, b\"styleSet\") => Some(Leaf),\n18821:         (Root, W, b\"repeatingSection\") => Some(Repeated),\n18822:         (Root, W14, b\"comboBox\" | b\"dropDownList\") => Some(List),\n18823:         (Root, W14, b\"date\") => Some(Date),\n18824:         (Root, W14, b\"docPartList\" | b\"docPartObj\") => Some(DocPart),\n18825:         (Root, W14, b\"repeatingSection\") => Some(Repeated),\n18826:         (Root, W15, b\"comboBox\" | b\"dropDownList\") => Some(List),\n18827:         (Root, W15, b\"date\") => Some(Date),\n18828:         (Root, W15, b\"docPartList\" | b\"docPartObj\") => Some(DocPart),",
      "nearest_function_header": "18683: fn toc_property_child_state(",
      "cfg_basis": "ordinary definition/call, no local cfg(test) exclusion identified in cited extent"
    },
    {
      "path": "crates/rdocx/src/field.rs",
      "line": 18828,
      "text": "        (Root, W15, b\"docPartList\" | b\"docPartObj\") => Some(DocPart),",
      "nearby": "18822:         (Root, W14, b\"comboBox\" | b\"dropDownList\") => Some(List),\n18823:         (Root, W14, b\"date\") => Some(Date),\n18824:         (Root, W14, b\"docPartList\" | b\"docPartObj\") => Some(DocPart),\n18825:         (Root, W14, b\"repeatingSection\") => Some(Repeated),\n18826:         (Root, W15, b\"comboBox\" | b\"dropDownList\") => Some(List),\n18827:         (Root, W15, b\"date\") => Some(Date),\n18828:         (Root, W15, b\"docPartList\" | b\"docPartObj\") => Some(DocPart),\n18829:         _ => None,\n18830:     }\n18831: }\n18832: // FX359_PROPERTY_GRAMMAR_PROPOSAL_END",
      "nearest_function_header": "18683: fn toc_property_child_state(",
      "cfg_basis": "ordinary definition/call, no local cfg(test) exclusion identified in cited extent"
    }
  ]
}
```

### Complete retained core caller inventory

```json
{
  "parse_inline_run_with_property": [
    {
      "path": "crates/rdocx-oxml/src/content_control.rs",
      "line": 1601,
      "text": "                                        let run = parse_inline_run_with_property(&raw, &self.content_word_prefixes, None, None, None, Some(capture))?;"
    },
    {
      "path": "crates/rdocx-oxml/src/content_control.rs",
      "line": 3193,
      "text": "    parse_inline_run_with_property(xml, inherited, input, text_facts, None, None)"
    },
    {
      "path": "crates/rdocx-oxml/src/content_control.rs",
      "line": 3196,
      "text": "fn parse_inline_run_with_property("
    },
    {
      "path": "crates/rdocx-oxml/src/content_control.rs",
      "line": 3507,
      "text": "                let run = parse_inline_run_with_property("
    }
  ],
  "retained_root_plan": [
    {
      "path": "crates/rdocx-oxml/src/content_control.rs",
      "line": 1862,
      "text": "                let plan = crate::text::retained_root_plan("
    },
    {
      "path": "crates/rdocx-oxml/src/content_control.rs",
      "line": 3976,
      "text": "        let plan = crate::text::retained_root_plan(raw, original, &bindings, budget)?;"
    },
    {
      "path": "crates/rdocx-oxml/src/content_control.rs",
      "line": 4011,
      "text": "        let plan = crate::text::retained_root_plan("
    },
    {
      "path": "crates/rdocx-oxml/src/revision.rs",
      "line": 1531,
      "text": "            let plan = crate::text::retained_root_plan("
    },
    {
      "path": "crates/rdocx-oxml/src/revision.rs",
      "line": 1588,
      "text": "        let plan = crate::text::retained_root_plan("
    },
    {
      "path": "crates/rdocx-oxml/src/ruby.rs",
      "line": 282,
      "text": "                let plan = crate::text::retained_root_plan(raw, &original, &destination, budget)?;"
    },
    {
      "path": "crates/rdocx-oxml/src/ruby.rs",
      "line": 627,
      "text": "                let plan = crate::text::retained_root_plan(raw, &original, &destination, budget)?;"
    },
    {
      "path": "crates/rdocx-oxml/src/ruby.rs",
      "line": 670,
      "text": "        let plan = crate::text::retained_root_plan(fragment, original, &destination, budget)?;"
    },
    {
      "path": "crates/rdocx-oxml/src/text.rs",
      "line": 31745,
      "text": "    let plan = retained_root_plan(raw, word_prefixes, &destination, budget)?;"
    },
    {
      "path": "crates/rdocx-oxml/src/text.rs",
      "line": 31755,
      "text": "    let plan = retained_root_plan(raw, prefixes, destination, budget)?;"
    },
    {
      "path": "crates/rdocx-oxml/src/text.rs",
      "line": 31771,
      "text": "pub(crate) fn retained_root_plan<'a>("
    }
  ],
  "emit_retained_roots": [
    {
      "path": "crates/rdocx-oxml/src/ruby.rs",
      "line": 683,
      "text": "            *fragment = crate::text::emit_retained_roots(fragment, plan)?.into_owned();"
    },
    {
      "path": "crates/rdocx-oxml/src/text.rs",
      "line": 31756,
      "text": "    emit_retained_roots(raw, plan)"
    },
    {
      "path": "crates/rdocx-oxml/src/text.rs",
      "line": 31906,
      "text": "pub(crate) fn emit_retained_roots<'a>("
    },
    {
      "path": "crates/rdocx-oxml/src/text.rs",
      "line": 38131,
      "text": "        let expected = super::emit_retained_roots(raw, plan()).unwrap();"
    }
  ],
  "from_raw_with_texts": [
    {
      "path": "crates/rdocx-oxml/src/ruby.rs",
      "line": 423,
      "text": "        Self::from_raw_with_texts(raw, word_prefixes, None, None, None)"
    },
    {
      "path": "crates/rdocx-oxml/src/ruby.rs",
      "line": 426,
      "text": "    pub(crate) fn from_raw_with_texts("
    },
    {
      "path": "crates/rdocx-oxml/src/text.rs",
      "line": 23002,
      "text": "                            CT_Ruby::from_raw_with_texts("
    },
    {
      "path": "crates/rdocx-oxml/src/text.rs",
      "line": 23009,
      "text": "                            CT_Ruby::from_raw_with_texts(&raw, &prefixes, None, None, capture)?"
    }
  ],
  "from_xml_with_prefixes_in": [
    {
      "path": "crates/rdocx-oxml/src/drawing.rs",
      "line": 633,
      "text": "                    let drawing = CT_Drawing::from_xml_with_prefixes_in("
    },
    {
      "path": "crates/rdocx-oxml/src/drawing.rs",
      "line": 2397,
      "text": "        let drawing = Self::from_xml_with_prefixes_in(reader, &[], &[], None, None, Some(&capture))?;"
    },
    {
      "path": "crates/rdocx-oxml/src/drawing.rs",
      "line": 2407,
      "text": "        Self::from_xml_with_prefixes_in(reader, prefixes, ancestor_prefixes, None, None, None)"
    },
    {
      "path": "crates/rdocx-oxml/src/drawing.rs",
      "line": 2410,
      "text": "    pub(crate) fn from_xml_with_prefixes_in("
    },
    {
      "path": "crates/rdocx-oxml/src/text.rs",
      "line": 11193,
      "text": "                        let drawing = CT_Drawing::from_xml_with_prefixes_in("
    }
  ],
  "from_xml_with_prefixes_and_root_in": [
    {
      "path": "crates/rdocx-oxml/src/revision.rs",
      "line": 2328,
      "text": "                    runs.push(CT_R::from_xml_with_prefixes_and_root_in("
    },
    {
      "path": "crates/rdocx-oxml/src/revision.rs",
      "line": 2488,
      "text": "                    runs.push(CT_R::from_xml_with_prefixes_and_root_in("
    },
    {
      "path": "crates/rdocx-oxml/src/text.rs",
      "line": 11010,
      "text": "        let parsed = Self::from_xml_with_prefixes_and_root_in("
    },
    {
      "path": "crates/rdocx-oxml/src/text.rs",
      "line": 11031,
      "text": "                    let parsed = Self::from_xml_with_prefixes_and_root_in("
    },
    {
      "path": "crates/rdocx-oxml/src/text.rs",
      "line": 11062,
      "text": "        Self::from_xml_with_prefixes_and_root_in(reader, word_prefixes, root, text_facts, None, None)"
    },
    {
      "path": "crates/rdocx-oxml/src/text.rs",
      "line": 11065,
      "text": "    pub(crate) fn from_xml_with_prefixes_and_root_in("
    }
  ],
  "prepare_semantic_run_projection_in": [
    {
      "path": "crates/rdocx/src/document.rs",
      "line": 22634,
      "text": "        prepare_semantic_run_projection_in(run, capture)?;"
    },
    {
      "path": "crates/rdocx/src/document.rs",
      "line": 22639,
      "text": "fn prepare_semantic_run_projection(value: &mut CT_R) -> Result<()> { prepare_semantic_run_projection_in(value, None) }"
    },
    {
      "path": "crates/rdocx/src/document.rs",
      "line": 22641,
      "text": "fn prepare_semantic_run_projection_in(value: &mut CT_R, capture: Option<&rdocx_oxml::document::ParseCaptureWork<'_>>) -> Result<()> {"
    },
    {
      "path": "crates/rdocx/src/document.rs",
      "line": 22685,
      "text": "            SdtContent::Run(r) => prepare_semantic_run_projection_in(r, capture)?,"
    }
  ],
  "prepare_semantic_control_projection_in": [
    {
      "path": "crates/rdocx/src/document.rs",
      "line": 22631,
      "text": "        prepare_semantic_control_projection_in(control, capture)?;"
    },
    {
      "path": "crates/rdocx/src/document.rs",
      "line": 22671,
      "text": "fn prepare_semantic_control_projection(value: &mut CT_Sdt) -> Result<()> { prepare_semantic_control_projection_in(value, None) }"
    },
    {
      "path": "crates/rdocx/src/document.rs",
      "line": 22673,
      "text": "fn prepare_semantic_control_projection_in(value: &mut CT_Sdt, capture: Option<&rdocx_oxml::document::ParseCaptureWork<'_>>) -> Result<()> {"
    },
    {
      "path": "crates/rdocx/src/document.rs",
      "line": 22686,
      "text": "            SdtContent::ContentControl(c) => prepare_semantic_control_projection_in(c, capture)?,"
    },
    {
      "path": "crates/rdocx/src/document.rs",
      "line": 22697,
      "text": "        prepare_semantic_control_projection_in(control, capture)?;"
    },
    {
      "path": "crates/rdocx/src/document.rs",
      "line": 22709,
      "text": "        prepare_semantic_control_projection_in(control, capture)?;"
    },
    {
      "path": "crates/rdocx/src/document.rs",
      "line": 22724,
      "text": "            CellContent::ContentControl(c) => prepare_semantic_control_projection_in(c, capture)?,"
    },
    {
      "path": "crates/rdocx/src/document.rs",
      "line": 22805,
      "text": "            BodyContent::ContentControl(c) => prepare_semantic_control_projection_in(c, capture)?,"
    }
  ],
  "prepare_semantic_table_projection_in": [
    {
      "path": "crates/rdocx/src/document.rs",
      "line": 22682,
      "text": "            SdtContent::Table(t) => prepare_semantic_table_projection_in(t, capture)?,"
    },
    {
      "path": "crates/rdocx/src/document.rs",
      "line": 22693,
      "text": "fn prepare_semantic_table_projection(value: &mut CT_Tbl) -> Result<()> { prepare_semantic_table_projection_in(value, None) }"
    },
    {
      "path": "crates/rdocx/src/document.rs",
      "line": 22695,
      "text": "fn prepare_semantic_table_projection_in(value: &mut CT_Tbl, capture: Option<&rdocx_oxml::document::ParseCaptureWork<'_>>) -> Result<()> {"
    },
    {
      "path": "crates/rdocx/src/document.rs",
      "line": 22723,
      "text": "            CellContent::Table(t) => prepare_semantic_table_projection_in(t, capture)?,"
    },
    {
      "path": "crates/rdocx/src/document.rs",
      "line": 22804,
      "text": "            BodyContent::Table(t) => prepare_semantic_table_projection_in(t, capture)?,"
    }
  ],
  "prepare_semantic_row_projection_in": [
    {
      "path": "crates/rdocx/src/document.rs",
      "line": 22683,
      "text": "            SdtContent::Row(r) => prepare_semantic_row_projection_in(r, capture)?,"
    },
    {
      "path": "crates/rdocx/src/document.rs",
      "line": 22700,
      "text": "        prepare_semantic_row_projection_in(row, capture)?;"
    },
    {
      "path": "crates/rdocx/src/document.rs",
      "line": 22705,
      "text": "fn prepare_semantic_row_projection(value: &mut CT_Row) -> Result<()> { prepare_semantic_row_projection_in(value, None) }"
    },
    {
      "path": "crates/rdocx/src/document.rs",
      "line": 22707,
      "text": "fn prepare_semantic_row_projection_in(value: &mut CT_Row, capture: Option<&rdocx_oxml::document::ParseCaptureWork<'_>>) -> Result<()> {"
    }
  ],
  "prepare_semantic_cell_projection_in": [
    {
      "path": "crates/rdocx/src/document.rs",
      "line": 22684,
      "text": "            SdtContent::Cell(c) => prepare_semantic_cell_projection_in(c, capture)?,"
    },
    {
      "path": "crates/rdocx/src/document.rs",
      "line": 22712,
      "text": "        prepare_semantic_cell_projection_in(cell, capture)?;"
    },
    {
      "path": "crates/rdocx/src/document.rs",
      "line": 22717,
      "text": "fn prepare_semantic_cell_projection(value: &mut CT_Tc) -> Result<()> { prepare_semantic_cell_projection_in(value, None) }"
    },
    {
      "path": "crates/rdocx/src/document.rs",
      "line": 22719,
      "text": "fn prepare_semantic_cell_projection_in(value: &mut CT_Tc, capture: Option<&rdocx_oxml::document::ParseCaptureWork<'_>>) -> Result<()> {"
    }
  ],
  "layout_story_body_in": [
    {
      "path": "crates/rdocx/src/document.rs",
      "line": 59458,
      "text": "    fn layout_story_body(&self, story: &StoryId) -> Result<rdocx_oxml::document::CT_Body> { self.layout_story_body_in(story, None) }"
    },
    {
      "path": "crates/rdocx/src/document.rs",
      "line": 59460,
      "text": "    fn layout_story_body_in(&self, story: &StoryId, capture: Option<&rdocx_oxml::document::ParseCaptureWork<'_>>) -> Result<rdocx_oxml::document::CT_Body> {"
    },
    {
      "path": "crates/rdocx/src/document.rs",
      "line": 59773,
      "text": "                    && let Ok(mut body) = self.layout_story_body_in(&story, capture)"
    }
  ],
  "navigation_exclusions_for_input_in": [
    {
      "path": "crates/rdocx/src/document.rs",
      "line": 59987,
      "text": "        input.sequence_snapshot = match self.navigation_exclusions_for_input_in(&input, capture) {"
    },
    {
      "path": "crates/rdocx/src/field.rs",
      "line": 3114,
      "text": "    ) -> Result<Option<Arc<rdocx_layout::WordSequenceSnapshot>>> { self.navigation_exclusions_for_input_in(input, None) }"
    },
    {
      "path": "crates/rdocx/src/field.rs",
      "line": 3116,
      "text": "    pub(crate) fn navigation_exclusions_for_input_in("
    }
  ],
  "parsed_physical_field_paragraph_in": [
    {
      "path": "crates/rdocx/src/field.rs",
      "line": 3368,
      "text": "            let paragraph = parsed_physical_field_paragraph_in(&source.xml, Some(body_work))?;"
    },
    {
      "path": "crates/rdocx/src/field.rs",
      "line": 3721,
      "text": "            let mut paragraph = parsed_physical_field_paragraph_in(&xml, Some(body_work))?;"
    },
    {
      "path": "crates/rdocx/src/field.rs",
      "line": 4305,
      "text": "                &parsed_physical_field_paragraph_in(&source.xml, Some(body_work))?,"
    },
    {
      "path": "crates/rdocx/src/field.rs",
      "line": 4545,
      "text": "            let paragraph = parsed_physical_field_paragraph_in(&source.xml, Some(body_work))?;"
    },
    {
      "path": "crates/rdocx/src/field.rs",
      "line": 26523,
      "text": "    parsed_physical_field_paragraph_in(xml, None)"
    },
    {
      "path": "crates/rdocx/src/field.rs",
      "line": 26526,
      "text": "fn parsed_physical_field_paragraph_in(xml: &[u8], capture: Option<&ParseCaptureWork<'_>>) -> Result<CT_P> {"
    },
    {
      "path": "crates/rdocx/src/field.rs",
      "line": 26622,
      "text": "                    let paragraph = parsed_physical_field_paragraph_in(&fragment, capture)?;"
    },
    {
      "path": "crates/rdocx/src/field.rs",
      "line": 26711,
      "text": "                    let paragraph = parsed_physical_field_paragraph_in(&fragment, capture)?;"
    }
  ],
  "paragraph_fragment_with_bindings_in": [
    {
      "path": "crates/rdocx/src/field.rs",
      "line": 26618,
      "text": "                    let fragment = paragraph_fragment_with_bindings_in("
    },
    {
      "path": "crates/rdocx/src/field.rs",
      "line": 26707,
      "text": "                    let fragment = paragraph_fragment_with_bindings_in("
    },
    {
      "path": "crates/rdocx/src/field.rs",
      "line": 27054,
      "text": "    paragraph_fragment_with_bindings_in(raw, start_len, bindings, None)"
    },
    {
      "path": "crates/rdocx/src/field.rs",
      "line": 27057,
      "text": "fn paragraph_fragment_with_bindings_in("
    }
  ]
}
```
