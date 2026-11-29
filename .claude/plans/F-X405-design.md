# F-X405, Preserve current Body ownership through empty nested template results

**Status**: draft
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
