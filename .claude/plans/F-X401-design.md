# F-X401, Preserve inherited namespace scope in ordinary section readers

**Status**: completed
**Sprint**: S96.1
**Size**: M
**Depends on**: none

## Problem

The independently recorded composed F399 failure is an ordinary section-owner context deficit. In `.claude/reviews/F-X399-composed-body-frontier-pass-1.md`, SHA `186b5b32934602a9ec25b65d109101a602f1a938934d17541f2192a824335787`, the repaired direct case passes, then the body ordinary-reopen case changes its actual header vector from default/h1 to default/decoy followed by default/h1. Imported typed references were correct. This is neither a new F399 PPr regression nor a rollback of integrated F400.

At `crates/rdocx-oxml/src/document.rs:15409` the document reader supplies body-local differences as the body owner operand while keeping actual inherited declarations in the separate rich prefix scope. At the section boundary at lines15018 through15025, merging that operand with section-local differences leaves inherited foreign bindings unavailable to raw preservation. The section parser uses that incomplete owner map at line11293 and ordinary raw-child capture at lines11625 and11915. A declarations-only root has no retained root-attribute record to rescue the missing context. `crates/rdocx-oxml/src/revision.rs:2326` through2337 independently supplies only local differences to the PriorSectionProperties reader. That second deficit is source-visible. No revision runtime failure has yet been established.

## Spec reference

- `docs/hld/04-opc-and-packaging.md`, "The package", ordinary main-document admission and first section selection at lines403 through418, modeled-owner namespace and root-attribute retention at lines891 through1003.
- `docs/hld/10-bindings-spec.md`, "Native Word facade stability", existing section and prior-property projections, "Live Word sections and rich related owners", and "Word checked XML owner authority". Ordinary import is distinct from checked replacement.
- `docs/hld/12-testing-strategy.md`, "Test taxonomy", ordinary caller/lifecycle discrimination and the checked standalone section-fragment controls immediately preceding that section.
- `docs/hld/14-development-backlog.md`, F-X401 and Q-S961-INT-1300.

## Approach

Complete the preservation owner operand at the two ordinary Start-section boundaries only. In the body branch, form the inherited base with existing `namespace_bindings(word_prefixes)`, overlay the existing explicit `owner_bindings` with `merged_owner_bindings`, then overlay every actual section-root declaration. Obtain that last decoded local vector with existing `local_namespace_overrides(e, &[])`. Its empty inherited argument deliberately retains redundant actual declarations, so an explicit root declaration still wins when an explicit owner operand differs from the rich inherited scope. This establishes precedence inherited rich facts, explicit owner facts, actual section-local declarations. Keep the existing effective `prefixes` argument for typed parsing. Do not replace the entire parent namespace context with foreign w.

For PriorSectionProperties, form the inherited base from the revision reader's actual `word_prefixes` and overlay every actual nested section declaration with the same existing helpers. This caller has no separate explicit owner operand. Keep the existing root event, reader, optional consumer argument and result construction. Do not change PriorTableProperties or other revision content actions.

Do not change document-to-body line15409, general CT_Body owner transport, shared namespace helpers, CT_SectPr's common parser, raw closure, ordinary writer, root-attribute machinery, page-number special handling, styles frames, admission or error conversion. Retain the existing local-declaration validation point after `word_prefixes_at`. No new helper, module, file, crate, trait, generic parameter, feature or public API is authorized. The sole plan artifact is the explicitly authorized workflow file. New tests go in the three existing test modules in lower document.rs, revision.rs and Native document.rs.

Existing signatures remain `CT_Document::from_xml(xml: &[u8]) -> Result<Self>`, `CT_Document::to_xml(&self) -> Result<Vec<u8>>`, `CT_SectPr::from_xml(reader: &mut Reader<&[u8]>) -> Result<Self>` and `CT_SectPr::to_xml<W: Write>(&self, writer: &mut Writer<W>) -> Result<()>`. Native `Document::from_bytes(bytes: &[u8]) -> Result<Self>` and `Document::to_bytes(&mut self) -> Result<Vec<u8>>` remain unchanged. No numeric conversion, default, setter, handle lifetime, binding export or semver surface changes. Affected ordinary output may acquire required namespace declarations on raw children. Their protected interiors and physical relative order remain exact.

## Consumer map

| Rule | Entry points and outputs | Shared provider and caller policy | Lifecycle stages compared |
|---|---|---|---|
| First body Start section | `CT_Document::from_xml` to `CT_Body::from_xml_with_read_output` to first Start sectPr | Fill inherited facts only at section boundary, preserve explicit owner and actual local precedence | Import, typed vectors, ordinary section write, canonical document reopen and second write |
| Other body-reader callers | Existing `CT_Body::from_xml_with_prefixes_and_owner_bindings_until(reader, word_prefixes, owner_bindings, end_local_name, control_facts)` | Same repaired Start branch, actual supplied scope only. No invented ancestor facts | Direct caller with inherited facts and explicit owner, local override, next sibling and exact reader end |
| Prior section projection | Existing crate-private `CT_Revision::from_raw(Vec<u8>, &[String]) -> Option<Self>`, `content() -> &RevisionContent`, `PriorSectionProperties(Box<CT_SectPr>)` | Existing constructor and revision admission/fallback. Namespace completion changes the typed projection's raw-child closure | Genuine successful construction, extracted typed section ordinary write/reopen. Separately retain revision raw XML |
| PPr section | paragraph_properties.rs:1284 through1316 calls `CT_SectPr::from_xml_with_styles_observation` | F399 owns PPr scope enrichment and styles observation. No F401 edit or adoption of worker source | Complete original F399 matrix and actual frames after provider composition, including unchanged negative vectors |
| Checked Start section | `CT_SectPr::from_xml_fragment_checked` at document.rs:11233 | Integrated F400 supplies complete root bindings. Admission precedes construction | Existing F400 direct/error tests and focused composition remain passing |
| Empty and rootless | Checked/body Empty use `from_empty_root`, rootless `from_xml` and internal prefix/owner wrappers use no root event | No opaque children on Empty roots. Rootless readers use only supplied bindings and retain their legacy contract | Root attribute partner, Empty and explicit Start/End forms, explicit rootless supplied scope and empty scope |
| Duplicate body section | Later Start/Empty sectPr becomes `BodyContent::RawXml` | Existing raw path and body operand stay unchanged | First selected section identity and exact later opaque section retained, no broad duplicate repair |
| Native package | `Document::from_bytes`, `section(0)`, `SectionRef::properties`, `header_text`, `to_bytes` and reopen | Real OPC header relationship and package owner, ordinary import/save rather than checked replacement | Imported typed IDs and owner, forced ordinary save, reopened IDs/text, foreign name/attribute/order custody |
| Installed and application consumers | Existing Python Document open/save/sections and section header access. No new binding callable | Same Native ordinary readers. Checked Section.replace_xml remains separately owned by F400 | Final installed ordinary-import/save/reopen smoke, Word/schema and full sprint union |

The direct CT_SectPr source-call inventory includes only the body Start branch, revision prior-section branch, PPr styles-aware branch, checked Start, rootless wrapper and Empty controls above. Tests and downstream layout calls to the checked constructor do not create another ordinary adapter. No broad table, property or rendering change is inferred.

## Behavior contracts and evidence

| Surface or placement | Exact behavior and boundary examples | Primary source identity and location | Local discriminator or pending evidence |
|---|---|---|---|
| Actual scope | Decode namespace values through existing helpers. Rich inherited facts fill gaps, explicit owner overrides them, every actual local declaration wins last | numbering.rs:667,1871,1906 and body document.rs:15018 | Explicit conflicting owner and redundant local declaration, plus document/body/section declaration locations |
| Genuine references and foreign decoys | q is Word, w is foreign, rel is relationships. Only actual Word header/footer elements with qualified relationship IDs enter typed vectors | CT_SectPr parsing and recorded actual composed failure | default/h1 only after reopen, no default/decoy. Literal zero/one/many ID/type/order expectations |
| Raw children and attributes | Foreign element/attribute expanded names, unqualified attributes, local shadows and restored siblings retain meaning. Closure may add declarations outside the protected payload | Existing raw capture and section schema-boundary writer | Ordered literal name/URI/attribute/value vector, exact entity-bearing interior bytes, no substring-only custody claim |
| Section placement | First direct body sectPr is typed, later owners stay opaque. Prior properties are the nested section under qualified sectPrChange, not a new body owner | document.rs:15018,15056 and RevisionContentAction at revision.rs:309 | First/later sections, section counts, retained order and prior/current separation |
| Prior construction | Use an admitted canonical-w/foreign-x case, requiring `Some` and `PriorSectionProperties` before preservation assertions | Existing supported fixture revision.rs:2920 and content assertion2943, actual `from_raw` path at608 and709 through800 | Projected section serialization detects lost x meaning. Serializing only retained revision raw XML cannot qualify this repair |
| Empty/rootless | Empty captures root attributes using actual prefixes and has no child closure. Rootless receives no physical root and reconstructs no unavailable declarations | document.rs:11126,11206 through11228,11251,15056 | Existing root-attribute controls plus explicit supplied-binding and bare legacy controls |
| Refusals and first errors | Preserve checked strict errors and ordinary omission/raw fallback. No schema-wide validation, new namespace rejection or changed priority | Existing checked calls11233, F400 strict test27000, revision `from_raw_with_read_output` fallback policy | Exact existing InvalidValue messages for bad reference scope/type, malformed closing-tag cause, ordinary invalid partner and paired early/late failure |

Design product source base is the supplied canonical `sprint/s96.1` HEAD36c3766e. Root subsequently recorded F401 registration at9ddd848a with no product-source changes. At this read, lower document SHA is `c140020e41a9db3b3827f49fab125b11947ea8492f718c9fd496886fe60bbd72`, revision `2a9afc98b2305087c814ffefa759bd68438fc732d35ee31a927acfc75523fb47`, numbering `06559344185e57f3ac9e8fbdac6da0b0d03efe3cd37f1acdde3291ed16a04e2c`, Native document `6300663374965fc6d0fa7efb1100774424fc001f776c16ff20589ca73833fc56`. These are local primary implementation pins, not external compatibility evidence. No Python-oracle parity, native-produced fixture, schema or Word result is claimed.

## Dependency readiness

Formal dependencies: none. F401 delivery status remains in-progress/codex after reviewed local integration. The claim used work/f-x401-codex, Base0aaa4961f01d1048f46ec3ffa4c094d68cfae11e. Its clean worker and target are removed after verified permanent custody, with branch retained. Local implementation, scoped verification and actual independent microscope pass. Preparation uses the sprint-final-acceptance checkpoint, keeps this plan approved and leaves shared delivery status unchanged. Final integrated acceptance is still pending.

F400's reviewed source is integrated at30618 and its worker/target was removed after archive. Reviewed does not mean formally completed. There is no invented F400 provider-completion gate and no formal F399 dependency edge. F399 is now reviewed and locally integrated at149960bf after exact provider adoption and complete actual matrix/Native composition. Its source lease is released after verified custody and clean worker removal. F401 implemented lower document.rs, revision.rs and existing Native document.rs tests under its isolated source lease, which is now released. At most two product writers and one Rust compiler lane remain the sprint limits. It has not imported F399 or F400 worker code. Held sibling trees remain untouched and unread.

## Acceptance criteria

| ID | Input or setup | Expected observation or refusal | Consumers | Local test | Final gate or pending evidence |
|---|---|---|---|---|---|
| A1 | Declarations-only first body section, inherited q Word/w foreign/rel relationships, foreign header before one real header and foreign footer after | Exact default/h1 header vector, no footer, no decoy promotion before and after ordinary section write/canonical reopen | Body and lower document | `ordinary_body_sections_preserve_inherited_foreign_names_through_reopen`, actual OLD RED and FIXED GREEN | Original complete F399 matrix after composition |
| A2 | Namespace declarations at document, body and section boundaries, local shadow/restored sibling, explicit owner conflict and redundant root declaration | Effective expanded names and exact typed ID/type/order. Actual local beats explicit owner, explicit owner beats inherited missing facts | Full document and explicit body wrapper | Same lower test with bounded rows | Integrated full/hash union |
| A3 | Genuine admitted prior-section constructor with inherited x, protected opaque payload and one real reference | Some/PriorSectionProperties first, extracted typed section retains bound x names/attrs/order after canonical write/reopen. Revision retained XML remains exact | Revision typed projection | `prior_section_properties_preserve_inherited_opaque_names_when_serialized`, actual OLD semantic RED and FIXED GREEN | Installed/native/schema/full union as applicable |
| A4 | Zero/one/many real references, current/prior separation, duplicate later section, Empty/rootless/root-attribute partners | Exact literal census and physical order, first section remains selected, no opaque loss, no invented context | All inventoried section adapters | Bounded lower/revision controls and existing F400 direct controls | Complete F399 matrix and full union |
| A5 | Invalid/missing/foreign/unqualified ID, invalid type, malformed closing tag and namespace/attribute failures beside valid input | Existing exact error/cause or raw fallback at its original boundary. Early failure beats later failure, no partial Native publication | Ordinary and checked readers | `ordinary_section_scope_keeps_existing_admission_and_reader_boundaries` plus existing checked strict cases | Final full/installed refusal checks |
| A6 | Imported real OPC package header ID and text, foreign-x header/footer decoys and protected payload, unrelated paragraph | Actual owned header ID/text and section owner unchanged across import/save/reopen. Exact foreign vector and payload retained, no typed decoy/footer, paragraph preserved | Native public ordinary route | `ordinary_imported_body_section_keeps_real_header_and_foreign_payload_on_save` in existing document.rs tests | Installed ordinary import/save, Word16.115/schema, full union |
| A7 | Isolated revert of each repaired boundary from GREEN, with the other fix retained | Body revert fails A1 at its semantic assertion, prior revert fails A3 after successful constructor. Exact restoration returns both GREEN | Two independent repaired sites | Separate body and prior sensitivity/restoration receipts | None |

All Q1300/backlog promises map to A1 throughA7. No added performance, layout fidelity, cached projection, mutation API or external parity claim is selected.

## Test matrix

| Case | Modes or state combined | Expected difference or agreement | Wrong implementation rejected |
|---|---|---|---|
| Body frontier | Foreign lexical w, one alias Word reference, declarations-only ancestor | Original h1 only through canonical w/r reopen, literal foreign header/footer URI and attributes | Self-relative deltas, lexical promotion or foreign-parent masking |
| Scope location | Document-only, body-local, section-local declaration rows | Same effective section meaning and protected payload | Fix that handles only main root or only local declarations |
| Precedence | Inherited x A, explicit owner x B, local x A repeated from inherited, then child x C and restored sibling | Explicit B without local, actual local A with local, child C only inside its scope | Overwriting owner facts with rich map or discarding redundant actual local declarations |
| Census | Zero real refs with opaque decoys, one real header, many headers/footers with distinct types and IDs | Literal vectors and order at import and reopen, no extra nodes | Filtering only h1, dropping footer, reordering or multiplicity loss |
| Opaque/root attributes | Declarations-only roots beside foreign and unqualified root attributes, nested shadow, entity text | Same expanded names/order, exact protected `a&amp;b` and nested payload bytes | Root-attribute record accidentally masking missing inherited map, rewriting interiors |
| Prior projection | Canonical w revision with x inherited from revision root, nested sectPr with no local declarations, local-x control | Existing successful typed admission, standalone projected output has correct closure, wrapper raw bytes unchanged | Testing only retained revision passthrough or an inadmitted fixture |
| Untouched adapters | Checked Start/Empty, body Empty, rootless supplied and absent context, first plus duplicate sections | Existing admission, attribute retention, first-owner and reader end behavior | Broad common-parser policy change |
| Native owner | Real internal header relationship and target, foreign-x decoys, ordinary model change then save | IDs/text/owner and physical foreign vector survive genuine package reopen | Lower-only result, invented ID, unchanged-byte bypass as sole evidence |
| Failure priority | Bad early attribute/declaration plus later malformed child, separate late-error partner | Same old-source concrete error/cause and publication state | New helper scan moving the first error or accepting previously refused XML |

Use bounded combinations above, not a Cartesian product. Default namespace/unqualified attribute distinctions remain covered by original F399 negatives and a focused foreign-default opaque payload row. Numeric setters, bindings, renderer algorithms and generic relocation operations are unchanged. No new collection publisher or cache invalidation operation exists in this change.

## Rejected alternatives

- Changing general document-to-body namespace transport broadens unrelated consumers for a section-only repair.
- Updating only the observed body example leaves the independently identified prior-section boundary incomplete.
- Using only `namespace_bindings(prefixes)` discards separately supplied explicit owner precedence.
- Keeping only local differences loses redundant local declarations when an explicit owner disagrees.
- Declaring foreign w on the canonical output parent misbinds generated Word nodes.
- Relaxing foreign decoy vectors, serializing only revision raw bytes, or reducing the F399 matrix conceals the defect.
- New namespace helpers, APIs or a generalized parser framework increase scope without an existing need.

## Test plan

Test gate: regression, verbatim from the backlog. Test names above are new test functions inside existing modules, not new files or helper functions. Reuse lower document tests' existing `section_expanded_named_facts` and `wrapped_fragment` where applicable. Use inline namespace-aware observations in revision/Native tests with literal independent expected vectors. Do not derive expected custody solely by filtering output against itself.

The body fixture must import successfully on OLD before its deciding reopen/vector check. For prior properties, construct `CT_Revision::from_raw(raw.into_bytes(), &[])` from a canonical Word `sectPrChange` with numeric id and author, foreign x declared on that revision root, nested sectPr and opaque x payload. Assert the actual prior projection variant. Serialize that `CT_SectPr` with its existing `to_xml` under a canonical w/r wrapper lacking x. Check its expanded names before reopening, then reopen and check typed/raw state on FIXED. This bypasses no admission and does not invent a public revision constructor. Preserve actual old constructor failure as setup failure if it occurs, revise the fixture against the existing supported x case, and never call it semantic RED.

For explicit body context, consume the real body opening event, compute its actual inherited prefix scope, and call existing `CT_Body::from_xml_with_prefixes_and_owner_bindings_until(&mut reader, &prefixes, &owner_bindings, b"body", None)`. Verify the following event after the matching body end. For rootless controls, consume the physical section opening in the fixture and call existing `CT_SectPr::from_xml_with_prefixes_and_owner_bindings(&mut reader, &prefixes, &bindings)` with both actual explicit context and the established bare legacy context. These are existing crate-private test routes, not new published APIs.

For Native A6, use `Document::new`, `set_header("F401 owned header")`, `add_paragraph("F401 unrelated")`, and `to_bytes` to produce the real package. Obtain the actual header ID from `section(0).unwrap().properties().header_refs`, and verify its actual internal header relationship/target in the package. Use existing `OpcPackage::from_reader(Cursor<_>)`, `get_part`, `get_part_rels`, `set_part` and `write_to(&mut Cursor<Vec<u8>>)` to install an ordinary main-document fixture containing that exact real ID. Keep root w canonical and use nonreserved foreign x and relationship alias rel. Native's independent publication namespace refusal remains authoritative. Foreign-w collision is the lower discriminator, not a promise to bypass Native's reserved-root refusal.

Import through public `Document::from_bytes`, observe `section(0).properties`, `header_text() -> Option<String>`, `text() -> String`, then use `add_paragraph("F401 force ordinary save")` before `to_bytes` and reopen. Inspect actual emitted main XML via `OpcPackage::get_part`. At import and saved/reopened epochs require exactly one foreign-x headerReference and footerReference with actual foreign attribute namespace/type, relationship-qualified decoy ID, exact original physical order around one genuine default Word header, and no genuine Word footer. Check nested opaque names, attributes and protected bytes. Recheck real relationship target/header part bytes and original text. This is ordinary Native package evidence, not a Word-produced oracle or a guaranteed additional OLD failure.

| Timing | Category | Test or command | Asserts |
|---|---|---|---|
| Local OLD/FIXED | Regression | A1 lower body and A3 prior-section tests in one lower lib batch | Actual independent imported-success premises, old semantic failures and fixed success |
| Local FIXED | Regression | A2/A4/A5 bounded controls, existing `checked_section_fragments_preserve_foreign_names_through_ordinary_reopen`, `checked_section_fragment_admission_and_root_controls_stay_strict`, `issue423_page_number_capture_preserves_actual_namespace_authority` | Precedence/shadows, Empty/rootless, duplicate selection, root attributes, strict causes and unchanged page number7 to27 behavior |
| Local FIXED | Integration/regression | A6 Native unit test in existing document.rs test module | Real IDs/owners and exact foreign custody through forced ordinary save/reopen |
| Local sensitivity | Regression | Revert only body boundary, run A1, restore exactly. Revert only prior boundary, run A3, restore exactly. Run both restored | Separate meaningful failure at each repair, exact source hashes restored and current artifact success |
| Local scope gate | Regression | `cargo check -p rdocx-oxml --all-targets`, affected lower lib tests, Native check/test with supported features, affected strict Clippy, fmt, prose, adapter drift, diff check and `/verify --scoped F-X401` | Actual source/build/artifact/test bindings and independent microscope until0D0S0N |
| Integrated composition | Regression | Root resumes complete unchanged F399 composed matrix and applicable styles/Native controls after integration | Actual complete census and frames, no substitution of F401-only cases for original F399 acceptance |
| Final sprint | Golden/full | `python3 scripts/hash_harness.py --check`, `/verify --full`, independent sprint review | All49 immutable comparisons, deterministic fonts, no unexplained delta |
| Final sprint | Application/schema/installed riders | Existing consolidated installed ordinary Python Document import/save and section header smoke, schema union and actual Word16.115 open/save/reopen | Actual producer/version/input/output identities and observations. Pending until performed |

Implementation uses the pinned Rust1.97.1 toolchain, locked/offline builds and the assigned unique worker target, one compiler lane, jobs2 and `RUST_MIN_STACK=8388608`. Native lib commands must use `--no-default-features --features render,html-import --lib`. A plain no-default-feature lib build has eight pre-existing unrelated test compile errors and is not a substitute. Whole suites and external oracles run once over the final integrated union, not per worker. F286 quiet campaigns remain deferred under root's existing record.

## HLD impact

- `docs/hld/04-opc-and-packaging.md`, "The package", ordinary section owner context and root-attribute versus raw-child namespace preservation.
- `docs/hld/10-bindings-spec.md`, "Native Word facade stability", existing section/prior-property projection preservation without a new public callable or broader admission.
- `docs/hld/12-testing-strategy.md`, section regression controls before "Test taxonomy", bounded ordinary body/prior/Native discrimination and two independent sensitivity controls.
- `docs/hld/14-development-backlog.md`, F-X401 mechanism and preserved qualification boundary.

## Risk routing

Apply `.claude/skills/risk-routing.md` and `.claude/skills/differential-testing.md`.

| Matched row | Extra checks added to the integrated union |
|---|---|
| Any parser or serializer | Preserve xsd:sequence slots and physical opaque order, exact protected payload bytes, qualified names and attribute meaning across ordinary write/reopen |
| Shared semantic behavior with multiple consumers | Same-input body/prior/check/PPr comparison, actual Native package route and complete F399 composition. Internal agreement is not external parity |
| Grammar, scope, compatibility mode or empty collection | Zero/one/many, local and inherited scope, local shadow restoration, Empty/rootless and first-error controls |
| Public API accepting raw XML bytes | Preserve current ordinary and checked admission, malformed/attribute/namespace refusal partners and Native publication atomicity. No new XML validation framework |
| Completion status, capability ownership or evidence adoption | Root reruns affected metadata checks after eventual completion. Product evidence reuse requires unchanged source/tools/input/configuration |

No new public API, dependency edge, layout algorithm, feature flag, oracle comparison implementation or performance budget is introduced. Existing final installed/schema/Word obligations remain pending and are unioned once.

## Hash harness

Expected preservation correction: raw descendants can gain required inherited namespace declarations. The actual body route is reachable through ordinary generated-document save/reopen. F400's unreachable checked-adapter conclusion must not be reused as a F401 zero-delta theorem.

Historical report `.claude/reviews/F-X399-baseline-applicability-pass-1.md`, SHA `34dfa88d4abfd4445e371ab144bcb63f135a08daee4e544dfeaa97a50d0ac17d`, and F400 report `79bd0e16e4cb847f958b95cec3ea8b1bc67f4f64c856a802db672cfee864ace2` identify seven input programs, not49 DOCX files. Harness SHA is `0d968b4bc9bbe931df6ba3a7a2192d048b5731b8584254206d67a96cf179adac`, generator SHA `4834205c6265b4ed57df698a3d4d2f53b8e7741eff8a6a64518f8a5f36cc15a6`, immutable49 manifest SHA `a15fbb00dd2dc2f2b1574cc208a6b2709a349cd1a31c3985221f816cb2ce47eb`.

Independent `.claude/reviews/F-X401-baseline-applicability-pass-1.md`, SHA `7867722961755d1fcd565b6296ee0964184df5e8e1e330eb2b47b3de70a91894`, reports0D0S0N and was read in full for this draft. Seven saved DOCX files have one direct body sectPr each and17 qualified header/footer references total. Every inspected section descendant/attribute uses inherited canonical Word/relationship bindings, with no section root attributes, local declarations, foreign or unqualified names. Children are empty headerReference, footerReference, pgSz, pgMar and optional titlePg. All seven page sizes are12240 by15840, all actual margin values are supported decimal integers, and all actual reference types/IDs select existing typed branches. The56 inspected available Word XML parts contain zero sectPrChange. All21 selected XML digest/absence entries still match. This supplies a bounded no-raw-trigger inventory, not a fresh F401 runtime, generator run or completed baseline gate.

Before the behavior commit, bind exact applicability to actual integrated source/generator identities. Inventory each of feature_showcase, proposal, quote, invoice, report, letter and contract across its document/styles/numbering XML, page1.png and pdf/pages/resources/bytes entries. Existing input evidence suggests no positive foreign-closure trigger in these recorded sections. It does not prove future unchanged bytes. Run all49 final integrated comparisons under deterministic fonts. Explain and independently review any real delta against current source. Never rerecord the immutable baseline or claim affected-entry identity from static absence alone.

## Implementation checklist

- [x] Independent contract review, resolve factual gaps and obtain root approval before claim.
- [x] Reconfirm current branch/status, pending F401 metadata and source pins, claim new worker and non-overlapping source/target/compiler leases.
- [x] Establish actual OLD body and admitted prior-section regression outcomes with exact artifacts and logs.
- [x] Implement only both ordinary Start-section boundary completions with existing helpers.
- [x] Qualify A1 throughA6, checked/Empty/rootless/errors/page-number controls and literal foreign custody.
- [x] Perform both separate meaningful reverts and exact restorations, then confirm restored GREEN.
- [x] Update exactly the four HLD files before source freeze, run scoped gate and independent real microscope until0D0S0N.
- [x] Confirm worker-local preparation readiness and preserve the sprint-final-acceptance debt in this plan and progress record.
- [x] Integrate through root, preserve permanent custody and remove the clean consumed worker and target.
- [x] Complete the actual unchanged F399 composition matrix and Native package lifecycle on the exact integrated provider union.
- [ ] Final installed/Word/schema/hash/full acceptance and metadata reconciliation through the existing sprint record.

## Open questions

| ID | Affected F-IDs and A-IDs | Decision and recommendation | Status and answer/source |
|---|---|---|---|
| Q-S961-INT-1300 | F401 A1 throughA7, F399 composed body frontier | Repair both ordinary section boundaries using complete actual inherited context and existing helpers, preserving explicit/local precedence and all current admission | Answered by INT registration under the standing recommendation ruling, actual contract53438759 and approved canonical plan. Implementation and full independent working passfc633d2c now qualify the bounded local repair |

Contract closure pass: every promised operation above names its existing callable path. There is no new API or invented binding representation. The prior-section fixture actually returns Some/PriorSectionProperties with exact retained revision bytes before its OLD semantic failure. Body custody, prior projection and redundant-local precedence have actual OLD/FIXED discrimination, and both separate site reverts/restorations detect their named failures. Native forced ordinary save is an OLD and FIXED passing preservation control. No new Q-ID is allocated. No provider completion, complete F399 census, external qualification or final acceptance is inferred from local preparation.


## Independent contract closure and approval

INT adopts independent contract pass1, report534387592d4303f1638c006f095d5e067aebf80504f1e1d853e61612d15173df, zero defects, smells and nitpicks, and approves the bounded two-boundary contract under the standing user ruling. Actual source pins, precedence, ordinary constructor/public consumer calls and final evidence limits are reconciled. No runtime, source claim, provider completion or final acceptance follows from approval. Root confirmed sprint/s96.1 and all three product source pins. Independent static baseline report78677229 remains a bounded current-input inventory, with all49 actual final comparisons pending.


## Local evidence and final sprint acceptance checkpoint

**Checkpoint**: sprint-final-acceptance

The current three Rust and four HLD files match the reviewed seven-file freeze, full diff SHAa73e1a97c03dc4463497b41950dc98940c2421817ed8ea4885e50137ba9be061. Actual independent full working microscope .claude/reviews/F-X401-working-pass-1.md, SHAfc633d2cd24e1439611eeb3c38224b2681f3c87e9c342331d1fb212e4ce3efa1, reports0 defects,0 smells and0 nitpicks. That historical review does not assume strict-check success. Separately, actual joint strict Clippy session97521 exits0 with build-finished success=true and no warning/error diagnostics. Workspace formatting, tracked prose, adapter drift and diff checks each exit0. Source and HLD are unchanged after that review and those checks.

| Local obligation | Actual evidence and scope |
|---|---|
| Body and prior regressions | OLD lower binarye96d1762 detects genuine body QName custody loss after import/reopen/typed vectors and prior x loss only after Some/PriorSectionProperties/raw-exact. FIXED lower450783b1 passes all seven exact planned bodies,24 body observations and6 prior observations |
| Precedence and controls | OLD redundant-local row wrongly retains urn:explicit. FIXED literal expected urn:inherited passes beside explicit-owner, child-shadow and sibling-restoration controls. Reader boundaries, Empty/rootless, duplicate/raw/omission, checked strict errors and page-number controls pass |
| Native ordinary package | OLD binarye8f9c1a and FIXEDe672fa03 each pass both actual real-header/target/part-bytes/text, unrelated paragraph, forced ordinary save and literal foreign QName/attribute/count/order/protected-payload epochs. This is a control, never a Native semantic RED claim |
| Independent sensitivities | Body-only f15eff0f fails body while prior passes, restored3aa767ca passes both. Prior-only0763cf74 fails admitted prior while body passes, restored2910e937 passes both. All current Rust bytes exactly match FIXED, retaining Native applicability |
| Evidence custody | Full OLD/FIXED/frozen sources, behavior-only and full diffs, all eight copied lib-test binaries, compiler JSON, exact catalogues, per-case stdout/stderr and hash manifests remain under .claude/scratch/F-X401-evidence with the existing progress record |

All applicable local implementation obligations are satisfied. The plan remains approved, F401 remains in-progress, and local integration is reviewed evidence rather than final delivery completion. Root still owes the complete unchanged F399 composition matrix, actual installed ordinary Python import/save/section-header smoke, actual Word16.115/schema qualification, all49 immutable deterministic hash comparisons, final integrated /verify --full and sprint review. F286 quiet campaigns retain their existing deferred disposition. No baseline was re-recorded and no zero-delta theorem is claimed from static applicability. Shared ledgers, done status and final plan completion wait for actual final acceptance.


## Local integration and custody checkpoint

F401 is reviewed and locally integrated atc728e4c42c0040c047036c1a99c0f620e6a26621. The plan remains approved with final acceptance pending. Post-status policy passes256 tests with2 skipped in75.333s. Permanent custody archive39bad4d8b56727041c72d8b642eb79cf200c35f13f41a9f9788a88506505404c verifies160 payloads. Every live selected payload was rechecked before normal clean worker and exact target removal, with the worker branch retained. Removed du-accounted bytes total7897018368, without an exact physical free-space claim. The source lease is released. F399 composition, installed Python, Word/schema, immutable49 hashes and full acceptance remain pending. No provider-prefix completion or final delivery is claimed.


## Actual F399 composition checkpoint

F399 integration149960bf matches the reviewed ten-file source union exactly. Its actual complete50-cell/95-observation matrix, preservation, geometry, four unchanged controls and real Native package lifecycle all pass, with scoped strict checks and independent full microscope42f707b3 clean. Lower artifact39980165 and Native artifactff2ea6c0 remain preserved in F399 permanent custody. This closes only the named focused composition obligation. Installed ordinary Python section consumers, Word/schema,49 immutable hashes and full sprint acceptance remain pending. Earlier pending-composition statements retain their historical epoch.
