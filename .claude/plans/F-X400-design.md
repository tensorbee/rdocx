# F-X400, Preserve foreign element namespaces in checked section fragments

**Status**: completed
**Sprint**: S96.1
**Size**: M
**Depends on**: none

## Problem

Q-S961-INT-1296 is independently established in report675f7ad69e281d777d637732d604a50d215a625d8a202a3943380eb8f612b470 against canonical899611f5 and the unchanged direct adapter in the F399 worker. At crates/rdocx-oxml/src/document.rs:11241 the checked fragment reader computes the root's complete prefix map. Line11242 then asks for local overrides relative to that same completed map. The result loses the actual root declarations from the owner-binding argument. A declarations-only root cannot retain these through an independent root-attribute record.

The F399 fixed4 imported direct vector contains only default/h1, but ordinary write/reopen produces default/decoy then default/h1. A correctly unmodeled foreign w child loses its namespace closure and acquires the ordinary parent's canonical Word binding. This is an existing adapter defect separate from F399's PPr enrichment. Preserve that failed epoch and unchanged acceptance.

## Spec reference

- docs/hld/04-opc-and-packaging.md, preserved unmodeled XML, namespace meaning and ordinary publication.
- docs/hld/12-testing-strategy.md, local discriminating regression, round-trip observations and actual application qualification.
- docs/hld/14-development-backlog.md, F-X400 and Q1296.

## Approach

Change only the Start-root adapter in CT_SectPr::from_xml_fragment_checked. Keep its successful word_prefixes_at result and derive the complete decoded owner bindings with existing namespace_bindings(&prefixes), replacing the self-relative local_namespace_overrides call. Keep existing admission calls, reader configuration, root event, typed parser and arguments unchanged. The helper is already imported. No new helper, API, module, crate or parser is needed.

The existing bindings_outside_retained_root and raw_with_external_bindings paths can then close opaque children over their actual inherited namespace meaning. Do not change those helpers, the ordinary writer, strict reference validation, parser error priority or any publication role. Empty-root handling remains unchanged and receives a control. Preserve child-local shadows and subsequent sibling restoration. Namespace declarations are decoded with the existing rules, without guessing authority from lexical prefix spellings.

Public signatures remain CT_SectPr::from_xml_fragment_checked(xml: &[u8]) -> Result<Self> and Document::replace_section_properties_xml(&mut self, index: usize, xml: &str) -> Result<()>. No numeric, binding export, collection, live-handle or ownership API change is selected. Replacement keeps its existing closed-candidate atomic failure behavior. Ordinary serialized bytes can gain required namespace closure on retained foreign elements. Opaque payload bytes, ordering and values remain intact. This is an intentional preservation correction, not a byte-identity promise for the affected fragment.

## Consumer map

| Rule | Entry points and outputs | Provider and caller policy | Lifecycle compared |
|---|---|---|---|
| Actual root namespace scope | Lower checked fragment Start entry and CT_SectPr ordinary to_xml | Existing decoded namespace_bindings, raw closure and section parser | Direct import, ordinary output, CT_Document reopen |
| Native physical section replacement | Document::replace_section_properties_xml at document.rs:41434 | Existing strict fragment admission, relationship-kind checks and staged mutation | Replacement, retained header text, package save/reopen |
| Other section consumers | PPr, body document and styles readers | Their existing owner-binding paths stay unchanged, F399 independently repairs PPr | Focused composition of F399 matrix after integration |
| Python and rendering | Existing Python Section.replace_xml at crates/rdocx-py/src/document.rs:1697-1708 calls Native section replacement. Rendering consumes the resulting model | No new entry point or installed export | Final installed Section.replace_xml same foreign-child/real-owner save-reopen smoke, full and Word/schema union |

Search all checked-fragment callers before implementation. Current concrete callers include Native section replacement and lower/layout tests. Do not infer that a same-named helper elsewhere has this adapter defect. No unrelated reader repair is authorized.

## Behavior contracts and evidence

| Surface | Exact behavior | Primary evidence | Local discriminator |
|---|---|---|---|
| Declarations-only root | q is Word, w is foreign, rel is relationships. Foreign w header/footer remain opaque and real q references remain typed | Current adapter11241-11246, helper numbering.rs:1871 and independent Q1296 report | Literal imported/reopened typed vectors plus expanded opaque names |
| Ordinary output | Generated canonical Word names remain Word while retained foreign names retain their original URI | Existing ordinary section writer and raw closure | Canonical w/r document parent, no whole-parent foreign-w workaround |
| Checked refusal | Missing, foreign and unqualified relationship IDs retain established refusal and error class/cause | Existing admit_word_xml and validate_word_owner_fragment before adapter | Valid partner plus each distinct refusal, no arbitrary Err credit |
| Native replacement | Valid real relationship remains owned, invalid replacement leaves complete package unchanged | Existing replacement method41434 and existing fx211 test | Header text, reference IDs, unrelated paragraph and save/reopen |

## Dependency readiness

No formal provider dependency. The defect is present in canonical899611f5, with F357 already integrated. F399 is a separate running story and its PPr source lease remains exclusive. F400 may change lower document.rs and existing Native document.rs unit tests in a distinct worktree. Do not edit F399's PPr, styles or integration_test.rs files. Serialize the compiler lane. Root reconciles F399's acceptance against the integrated F400 fix without treating F399 as complete or weakening its negatives.

## Acceptance criteria

| ID | Input | Expected observation | Consumers | Local evidence | Final evidence |
|---|---|---|---|---|---|
| A1 | Exact declarations-only q/foreign-w/rel root with opaque foreign header/footer and actual q header | Actual typed vector default/h1 before and after ordinary reopen, no decoy | Lower direct and CT_Document | New test in existing document.rs test module, actual OLD RED and FIXED GREEN | Integrated F399 matrix |
| A2 | Zero and multiple actual refs, inherited foreign x, child-local namespace shadow and next sibling | Exact reference ID/type/order, foreign expanded names, opaque payload and child order retained | Lower direct and ordinary output | Bounded variants in same test carrier, no Cartesian expansion | Full/hash union |
| A3 | Missing/foreign/unqualified ID, invalid type, malformed XML, empty section and opaque root attribute | Existing specific refusals, valid empty/opaque partner preserved | Checked fragment | Existing strict controls plus focused variants, no admission change | Integrated full |
| A4 | Native replacement with actual header owner plus foreign opaque child | Exact foreign header/footer namespace, attributes, count and physical order preserved, genuine header ID/text retained, no typed footer, unrelated paragraph unchanged, package reopens | Native Document | Extend existing fx211_section_xml_refuses_bad_references_and_preserves_owned_source with a separate declarations-only subcase and invalid atomic partner | Word/schema and installed/full union |
| A5 | Revert only the adapter repair after GREEN | A1 fails at its semantic assertion, restored repair passes | Lower direct | Meaningful isolated sensitivity with exact restoration and artifact binding | None |

## Test matrix

| Case | Modes | Required discrimination |
|---|---|---|
| Original frontier | Declared-only root, foreign lexical w, one real alias-qualified ref, ordinary parent w/r | Reject self-relative empty owner map and parent-wrapper masking |
| Opaque closure | Foreign x inherited from root, child-local override and following sibling | Reject omitted actual scope, flattened shadow scope and payload rewriting |
| Reference census | Zero/one/many actual refs with unknown neighbors | Reject dropping real refs, promoting decoys and reordering |
| Admission partners | Valid relationship/type beside each strict invalid partner | Reject weakened admission and generic arbitrary failure credit |
| Native owner | Existing real header and foreign unknown child through replacement/save/reopen | Reject lower-only success with wrong public package publication |

## Rejected alternatives

- Changing the reopen parent to foreign w misbinds generated canonical Word elements.
- Removing the decoy or changing its expected vector hides an actual preservation defect.
- Rewriting shared XML helpers or the section writer broadens a single adapter correction.
- Folding this change into F399 erases the independently identified defect boundary.

## Test plan

Test gate: regression. Use pinned Rust1.97.1, --locked --offline --jobs2, RUST_MIN_STACK8388608 and a unique worker target. Run long work with logs and one compiler lane. Use existing test modules only.

| Timing | Category | Check | Required outcome |
|---|---|---|---|
| Local | Regression | New ordinary checked-section regression in existing lower document.rs module | Same fixture OLD semantic RED, repaired typed/raw/reopen GREEN |
| Local | Native | Existing fx211_section_xml_refuses_bad_references_and_preserves_owned_source with separate declarations-only subcase | Exact package/reference/text and atomic refusal assertions |
| Local | Sensitivity | Isolated adapter revert and exact restoration | Meaningful A1 detection, restored success |
| Local | Scoped | Affected crate check, strict scoped Clippy, fmt, prose, adapter drift, independent microscope until0D0S0N | Actual successful commands bound to current source |
| Integrated composition | Regression | Existing F399 matrix and affected preservation tests after F400 integration | Original acceptance retained with actual final complete counts |
| Final sprint | Full/hash/native/schema/bindings | Existing /verify --full, immutable49 baseline harness, Word/schema and installed consumer union | Actual integrated evidence, no per-worker whole suites or oracle claim |

## HLD impact

- docs/hld/04-opc-and-packaging.md
- docs/hld/12-testing-strategy.md
- docs/hld/14-development-backlog.md

## Risk routing

Parser/serializer and shared scope semantics require expanded-name, shadow, opaque-payload and same-input lifecycle checks under differential-testing. Existing raw-XML public admission requires preserved valid input and malformed/refusal atomicity controls, without a new XML framework. Final integrated hash and Word/schema qualification remain mandatory. No performance or new public-binding claim is made.

## Hash harness

Affected ordinary fragments may gain required foreign namespace declarations, intentionally preventing false typed references. Before the behavior commit, inventory whether any of the49 immutable baseline generator routes invoke checked section replacement or checked fragment construction. Record exact applicable source identities and any affected expected deltas. Do not rerecord baselines or infer final zero delta from static applicability. Unexpected delta blocks integration.

## Implementation checklist

- [x] Independent contract closure and approval.
- [x] Claim distinct worker and source/target/compiler leases.
- [x] Actual OLD regression and bounded adapter correction.
- [x] Complete focused lower and Native evidence, meaningful sensitivity.
- [x] Update exactly the listed HLD files as current intent.
- [x] Scoped checks and independent clean microscope.
- [x] Write and validate the feature-local sprint-final-acceptance handoff.
- [x] Integrate, preserve permanent custody and remove the clean consumed worker and target.
- [x] Run the unchanged complete F399 matrix and Native package composition on the integrated provider union.
- [ ] Run installed Python Section.replace_xml, Word/schema, immutable49 hash and full sprint acceptance.

## Open questions

| ID | Affected criteria | Decision | Status/source |
|---|---|---|---|
| Q-S961-INT-1296 | F400 A1-A5 and F399 unchanged matrix | Correct the direct checked-section adapter as a separate story using existing decoded scope | INT recommendation adopted under standing user ruling. Design and local implementation qualified, final acceptance pending |

No material user product choice is outstanding. Claim, implementation, local evidence, integration and permanent custody are complete. Final acceptance remains pending.


## Independent contract closure

INT adopts contract pass1, report42a50eea1dd35a0580c13ddc206f986f85276e88cf3055e6db71a2915f0c826b, with zero defects, smells and nitpicks. The existing complete decoded root map, unchanged strict admission/error order, ordinary namespace closure and actual Native replacement carrier are reconciled. Approve the bounded design under the standing user ruling. No source implementation or runtime is inferred. The eight-file direct-name example scan is only preliminary applicability, with transitive baseline route assessment and final harness still due.


## Static baseline applicability adopted

INT consumes independent baseline pass1 report79bd0e16e4cb847f958b95cec3ea8b1bc67f4f64c856a802db672cfee864ace2, zero defects, smells and nitpicks. The seven baseline generators do not reach the standalone checked section adapter. The actual production incoming cut is Native replacement, with existing Python Section.replace_xml as a real wrapper caller and tests outside production example paths. Current normal save/reopen/render routes do not call this editing API. The report binds the generator, harness, adapter, Native, Python, layout and manifest identities.

This is static current-source applicability. No generator, harness or PDF fingerprint ran. Reconcile the final narrow behavior diff and source identities before the behavior commit, and check all49 immutable observations at the final integrated gate. No current or future zero-delta runtime result is claimed. The existing Python wrapper needs its actual installed final smoke. Native local evidence alone does not qualify Python execution.


## Native local test configuration

The first OLD lower lifecycle body builds and genuinely fails on the original extra default/decoy ordinary-reopen header. The independent lower admission/root body passes. OLD Native --no-default-features --lib does not build: eight existing unit-test calls outside F400 require render or html-import methods. This is a failed qualification configuration with no Native catalogue, body or semantic result. Preserve the actual failure and all lower evidence.

Use --no-default-features --features render,html-import --lib for the existing Native fx211 carrier, based on the actual Cargo.toml feature definitions. System fonts stay disabled. No unrelated test/source correction or new feature is selected. Run only the exact planned Native test after successful identified build and catalogue. Do not rerun unaffected OLD lower evidence solely for this configuration correction. At that configuration decision, product source remained unchanged pending actual Native OLD outcome and normal correction grant. Subsequent actual implementation evidence is recorded in the local checkpoint below.


## Q-S961-INT-1299, exact Native foreign-child custody discriminator

INT registers this S96.1 implementation-test finding under F400 and adopts independent report829d8c66e20bb1b78a1c8ec0aa81d7ad0e524ad65ee50b8df20d92dfa78276c0. The Native output substring urn:foreign also matches urn:foreign-x, so the prior assertion cannot prove retained foreign header/footer custody through the distinct Native publisher. This is a validation gap, not an observed product failure. Preserve ended full microscope pass1 and all actual prior GREEN, RED and sensitivity records unchanged.

Strengthen only the existing Native test at both replacement and saved-reopened epochs. Resolve actual published section element and attribute namespaces under its real ordinary canonical parent. Require exact foreign header/footer URI, local names, independent default/even types and qualified relationship decoy IDs, one of each in the original physical order. Require the genuine Word default package-owned header and no Word footer, with exact expected physical reference ordering. Preserve foreign payload/inner presence and protected entity bytes, original owner/text/unrelated paragraph and atomic refusal checks. Do not use a URI substring, lexical prefix alone, general XML equivalence or expected facts derived from that same output. No new helper, API, module or shipping change.

Run the affected Native body on a newly identified supported-feature artifact, then affected strict Native lint and formatting/prose checks. Unchanged lower, product and restored sensitivity evidence retain exact applicability. Independent changed-source microscope must follow. F399 composition and every final installed/Word/schema/hash/full gate remain pending. Next Q is1300 and next F-ID remains F-X401.


## Local implementation checkpoint

The claimed implementation changes only the existing checked Start-root binding extraction to namespace_bindings of the complete decoded prefix map. Actual OLD lower and supported Native bodies fail semantically. Fixed lower import/reopen and admission/root bodies pass, the adapter revert reproduces the original extra-decoy assertion, and exact restored source passes. Q1299 strengthens only the existing Native test and HLD12 statement. Its actual supported-feature Native body passes both epochs with exact expanded names, attributes, counts, order, original package ID/text and atomic refusal. No final application or installed evidence is inferred.

Independent full working pass2, reporte7eddc64cc70895f8601f399da51674457dd2446de26513ff9bfa94fad158f07, reports zero defects, smells and nitpicks. Root's final pass accepts the complete current five-file scope. Strict lower/Native all-targets/all-features lint and affected Native lint, formatting, prose,26 generated adapters and diff checks pass against the applicable source. Prior failed configurations, test-oracle gap and all historical outcomes remain distinct.

Baseline applicability is reconciled against the actual final diff: only the standalone adapter line changes production, all other Rust deltas remain in existing test modules, and generator/harness, Native editing implementation and Python wrapper production are unchanged. The independent static call-path inventory therefore remains applicable. Required opaque closure can alter affected fragment bytes intentionally. No baseline is changed and no final harness runtime result is claimed.

Prepare only the sprint-final-acceptance checkpoint. The plan remains approved, shared delivery status remains in-progress and final F399 composition, installed Python Section.replace_xml, Word/schema, all49 deterministic hash observations and /verify --full remain pending. Permanent custody, integration and normal clean worker/target removal belong to the integrator after consuming the handoff.


## Local integration checkpoint

F400 is locally integrated at30618fd839d1e6c26a405ed6070eb61ac7805740 and reviewed, with approved plan and final debt retained. Post-status policy passes256 tests with2 skipped in80.461s. Permanent custody archive211de57ab22a064cf95e5784716b68fb64bd15c8d3c7cfdc3ad3236923e80f13 reopens and verifies all223 payloads. Every live selected payload was rechecked before normal clean worktree and exact standalone target removal. The worker branch remains. The removed du-accounted bytes total9433489408, without an exact physical free-space claim. F399 composition, installed Python Section.replace_xml, Word/schema,49 deterministic hashes and full sprint acceptance remain pending. This is not formal dependency completion or final delivery.


## Actual F399 composition checkpoint

The current integrated union at149960bf completes the unchanged F399 matrix, preservation, geometry and four direct/body controls, plus the original Native package lifecycle. The matrix actually reaches50 logical cells,45 typed cells,5 strict refusals,95 observations and2 separate Style admission controls. Exact adopted F400/F401 provider files were authenticated before execution and match the integrated result. F399 full microscope42f707b3 is clean. Earlier pending-composition statements describe their historical checkpoint. Current installed Section.replace_xml, Word/schema,49 immutable hashes and full sprint acceptance remain pending.
