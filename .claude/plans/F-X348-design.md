# F-X348, Preserve relationship-based hyperlink anchors in copies

**Status**: approved
**Sprint**: S96.1
**Size**: S
**Depends on**: F-X331
**Test gate**: regression

Normal design revision3 aligns the current source, required contract sections, local/final evidence timing and INT-adopted presence rule. INT approves this revision after actual different-author contract assessment. No Source, Cargo or implementation claim. F331 actual LOCAL completion891151da and integrated71b2cb7d remain prerequisites satisfied in the current ancestor. Root authored this revision and cannot independently review it.

## Problem

The current collector records every qualified Word hyperlink anchor as a local bookmark reference, and the patcher rewrites it whenever a copied definition has a rename. A hyperlink carrying a qualified relationship id must keep its anchor unchanged. This affects template range copies and rich merge records, not only the newer first-copy template rule. Q-S961-INT-60 registered the existing fault as F348. Local hyperlinks without a qualified relationship id must retain all F331 first-copy and later-copy remapping semantics.

No s961-f348-design-1 custody folder exists. No HANDOVER.md exists in the combined s961-f331-f333-design-1 custody folder either. Its preserved F-X331-design.md:112/299/308 and contract-pass-3.md:72 provide historical Q-F331-4 observations, later routed by pass4 and canonical F331. They are not current runtime evidence or authority for a rejected F333 candidate. No held worktree was read.

## Spec reference

- docs/hld/10-bindings-spec.md:2955-3013, Native Word template rendering paragraph, actual owner-contained grammar, first iteration bookmark retention, later names, external HYPERLINK instruction target and three Native routes.
- docs/hld/10-bindings-spec.md:2893-2915, advanced merge paragraph, mail_merge_rich, mail_merge_sections_rich, independent record relationship/part allocation and atomic refusal.
- docs/hld/04-opc-and-packaging.md:185-201 and2248-2269, package relationship identity and owner-sorted relationship serialization, preserved external target/mode.
- Microsoft SDK3.0.1 Hyperlink remarks, ISO29500 first-edition hyperlink example, https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.hyperlink?view=openxml-3.0.1, target is selected through the associated relationship.
- Microsoft MS-OE376 section3.1.3.1.3 hyperlink, anchor/id attribute clauses, https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oe376/54a4ddbd-7262-47f3-8c94-56d2a7fd5e55, retrieved2026-11-14. Exact id precedence sentence: "If the id attribute exists, it shall supersede the value in the anchor attribute." No condition is stated on external mode, relationship type, nonempty value or successful target resolution. This primary clause is for the extended Ruby hyperlink model and is used for its explicit shared attribute semantics, not as a changed parent-placement claim for ordinary hyperlinks.

The old Q60 explanation that anchor necessarily names an external fragment is not established by that primary source. Correct justification: relationship id takes precedence and the anchor is not an active same-document local reference. Preserve it without asserting native navigation to a fragment or a Word test that never ran.

## Approach

Two existing semantic call sites in crates/rdocx/src/field.rs share one private semantic local-anchor projection. No public carrier, argument or module is added.

Exact proposed signature: fn local_hyperlink_anchor(element: &BytesStart<'_>, resolver: &NamespaceResolver) -> Result<Option<(Vec<u8>, String)>>. It first performs the ORIGINAL resolved_element_attribute(element,resolver,b"anchor",AttributeNamespace::Word) call. Preserve that first Result and its existing value decoding/errors. If it has no Word anchor, return its None without inventing new validation.

When the original anchor exists, inspect attribute KEYS for a relationship-namespace id using the existing resolver/namespace_matches(R_NS), without decoding id values. This is a presence scan, not a second validator. Use the existing iterator with duplicate checks disabled for that secondary scan. If a later syntactic error prevents qualification, stop that secondary scan and retain the original local-anchor result, rather than introduce an error that the old anchor getter had never reached. Valid admitted attributes are all inspected as needed. A proved qualified id returns None, even for empty/entity-spelled values. Otherwise return the SAME originally decoded key/value. The old anchor-validation boundary therefore cannot be swallowed by an early id guard. This does not make malformed input supported or change authoritative ingress/graph refusal.

1. collect_body_reference_values at15397 uses this projection for Word hyperlinks before pushing a reference. Ordinary field-instruction slots stay unchanged.
2. collect_body_reference_edits at16177 uses the same projection, the existing bookmark-name map and existing add_attribute_value_edit for the returned anchor key. It preserves the old value-map lookup and exact raw value-range edit, rather than calling a whole-element writer.

The helper owns existing anchor error order plus qualified-id/local-reference selection, with TWO actual consumers. It is not a forwarding wrapper. Keep the generic resolved_element_attribute at15659-15687 unchanged for all other consumers. Do not add a predicate/generic parameter to that helper or decode the unused id value. Source-level scan requests remain real work, no Source credit or quota is introduced.

A different prefix bound to the relationship namespace qualifies. Literal r bound to a foreign URI, unqualified id and foreign anchor/element keep their existing behavior. Relationship existence, type, mode, resolved target and nonempty value are not conditions for local rewriting. Actual owner-specific graph evidence must still resolve through the physical part's own .rels. Relationships are not global by id.

No relationship is removed, created, fetched or retargeted by this story. Existing fragment import may allocate a new r:id as before. Compare its edge by normalized owner+type+target+mode and actual remapped id, not by spelling alone. Anchor and every other retained attribute keep exact lexical bytes under this repair. Local no-id anchors still change only their value range when appropriate. Keep quotes, order, entity spellings, namespace declarations, tooltip/docLocation/history/tgtFrame, unknown attributes, mixed child content and all unrelated bytes. No whole element reserialization.

## Consumer map

| Execution path | Current source route | Required owner evidence |
|---|---|---|
| Template legacy render_template, grammar1 render_template_versioned and formatter render_template_with_formatter | template.rs::render_grammar and existing range preparation, field.rs::allocate_copied_story and patch_story_bookmark_names | actual range source owner, scoped source ledger and first-copy/local behavior |
| Rich per-record mail_merge_rich and combined mail_merge_sections_rich | field.rs::mail_merge_rich, mail_merge_sections_rich, remap_rich_body_content and remap_body_identities | record-scoped copied body and relationships, later records must not rename external anchors |
| Flat combined mail_merge_sections | field.rs::mail_merge_sections and later candidate remap_body_identities | affected common utility, retain local behavior and relationship-based anchor |
| Header/footer copied story | allocate_copied_story, patch_story_bookmark_names and remap_rich_record_companions | its own part .rels, including same rId with different main/header/footer targets |
| Body/table-cell/text-box payload | same namespace-aware body XML scanner visits nested qualified hyperlink elements | main-body or related owning part, not an invented separate textbox relationship part |
| Note/comment companions | existing field.rs companion copy and identity patching | actual copied note/comment owner .rels and shared-vs-copied policy, no change to import closure |
| Direct fragment freshen/append | freshen_content_fragment_identities reaches same collector/patcher | existing identity/link migration control, no added admission surface |
| Non-copy field references | F331 reference_instruction_target and field slots | unchanged local/targeted HYPERLINK instruction distinction |

Physical ownership follows the containing OPC part. A text box in a header uses the header relationship table, and a body text box uses the document table. Do not derive relationship ownership from hyperlink prefix, bookmark spelling, or rId coincidence. F338's template-textbox feature remains separately owned. Here test existing admitted text-box copy payload and retain existing refusal for currently unsupported active template markers. Do not widen grammar to make a fixture pass.

## Behavior contracts and evidence

| Surface | Exact contract | Evidence and discriminator |
|---|---|---|
| Qualified attributes | Only recognized Word hyperlink plus Word anchor and relationship-namespace id suppresses local collection/editing. Presence includes empty/entity-spelled id values. No id value decode or graph query is added. | Existing resolver, primary clause above, direct collector/forced-map patcher cases. |
| Template callers | Existing mutable render_template(&Value), render_template_versioned(&Value,u32) and render_template_with_formatter(&Value,formatter) each return Result<usize>. Grammar and original callback/count/error contracts stay unchanged. | Current document.rs53330-53367. Same fixture through legacy, grammar1 and formatter, zero/one/two copies. |
| Rich and flat callers | Existing mail_merge_rich(&MailMergeData,Option<&mut dyn FnMut(&MailMergeFormatContext, &mut MailMergeFormattedText)->Result<()>>) returns Result<Vec<Document>>. Sections-rich returns Result<Document>. Flat sections takes &[BTreeMap<String,String>] and returns Result<Document>. No signature changes. | Current field.rs5164/5190/5236 and owner-specific saved/reopened links. |
| Bindings | Existing Python Document.render_template(data, grammar_version=None or1) calls the same repaired native routes. No Python rich/formatter method and no CLI/WASM surface is added. Existing argument conversion and version refusal stay unchanged. | Current rdocx-py/src/document.rs13819, installed same-input Python rider at final union. |
| XML and errors | Existing permitted parent/payload/order stays unchanged, including admitted body/cell/textbox and related owners. No unsupported template grammar is made valid. Attribute, graph and transaction admission/refusal retain actual old first Results. | Exact byte-range patching, old error controls, held/live state and saved/reopened owner graph. No application/schema validation is inferred. |
| Lexical scope | F348 introduces no whole-element serialization. Preserve bytes retained by the existing carrier. Existing relationship-id import remapping and namespace closure remain separately attributable, not a promise of identical imported r:id spelling. | Direct scanner full-byte equalities and actual public owner+type+target+mode checks. |

A presence pre-scan must neither add a new malformed-input refusal nor swallow an old anchor-decoding error. Qualify actual old malformed/duplicate/value-error controls before claiming unchanged errors. If the proposed guard changes their ordering, preserve the original anchor-validation boundary within the two callers, without adding general validation or id-value decoding. No numeric/unit/getter/setter contract changes.

## Dependency readiness

F331 is completed in the authoritative run state, BACKLOG and CURRENT_SPRINT. Its local checkpoint891151da and integration71b2cb7d are current ancestors, with worker eb8061e1 retained in state. The actual gate had126 asserting rows,28operand-slot controls,96library controls and the exact44of70F329repins, with full/native/Word/final debt still explicit. Current field.rs and all358 canonical product inputs still match the F371 integrated source catalog before this design-only revision. No evidence is called fresh merely because the provider is done. F348 approval requires the independent semantic contract pass. Claim and Source require that approval plus rechecked provider ancestry.

## Acceptance criteria

| ID | Expected observation and retained scope | Local evidence | Final evidence |
|---|---|---|---|
| A1 | qualified Word hyperlink plus qualified relationship id retains its qualified Word anchor byte-for-byte through every existing copy route, including later copies/records where a same-spelled local bookmark is renamed. Body/header/footer anchors can deliberately share a spelling with a local bookmark to prove no name-only match. | public multi-owner fixture | Integrated regression/binding/risk union, no new oracle claim. |
| A2 | qualified Word hyperlink without relationship id remains a local reference: first template copy keeps globally unique local names, later copies rename target and anchor consistently. pre-existing duplicate-name policy remains exactly F331. Rich record identity renames remain unchanged. Include local anchors before/inside/after selected ranges and links into/out of related copied stories. | public local no-id controls | Integrated regression/binding/risk union, no new oracle claim. |
| A3 | namespace controls: Word and relationship aliases, foreign-rebound r prefix, foreign id, unqualified id, foreign anchor, foreign hyperlink, valid entity-spelled relationship id retained without value decoding here, and the existing decoded Word anchor selection, single/double quotes. Only a genuinely qualified relationship id suppresses local rewriting. The negative foreign-id controls still rename their Word anchor. Empty qualified id is preserved rather than treated as absent. | collector/patcher namespace and old-error cases | Integrated regression/binding/risk union, no new oracle claim. |
| A4 | owner graph controls: same rId used by main/header/footer for three distinct external targets, body/header text boxes, correctly copied relationship remap, external URL containing fragment, external DOCX target, internal edge, missing id, missing relationship, unresolved relationship and wrong-type edge. Last four preserve the existing graph admission/refusal and add no validation. If an existing public route refuses a malformed graph before remapping, record that actual refusal and test the bounded scanner separately, without claiming public admission. No network or native application used. | public owner graph plus bounded scanner refusals | Integrated regression/binding/risk union, no new oracle claim. |
| A5 | preserve full relationship-based hyperlink lexical start tag and anchor bytes, plus unknown child/raw payload and unaffected parts. Other identity edits still occur as before. XML namespace scopes and schema child order remain valid. Do not normalize unrelated anchors just because their semantic decoded value matches. Existing independent r:id import remapping/namespace closure is the exception described above, not a new F348 edit. | exact scanner bytes and public saved/reopen | Integrated regression/binding/risk union, no new oracle claim. |
| A6 | Original F331126-row assertion and F32970-row assertion, including44intentionalF331changes and26unchanged rows, remain required and expectations untouched absent separately proved/reviewed intentional deltas. Short same-input local controls cover all three template routes. Full unchanged binaries run once at integrated acceptance. | short local first-copy controls, original whole functions at final | Integrated regression/binding/risk union, no new oracle claim. |
| A7 | no-op/refused transaction leaves template/document bytes and live handles unchanged. Match selected anchor values, output local references, actual per-owner relationship target/mode and unchanged children independently rather than testing absence of a bad substring alone. | public no-op/refusal and held handles | Integrated regression/binding/risk union, no new oracle claim. |

## Test matrix

| Case | Combined states/owners | Expected result | Wrong implementation rejected |
|---|---|---|---|
| C1 | Later template copy, external qualified id plus same-spelled local bookmark, legacy/grammar1/formatter | External anchor retained, local no-id reference follows its copied definition, counts and output order agree. | Only patching one route or disabling every local rename. |
| C2 | Direct collector and forced patch map, relationship aliases, empty/entity-spelled id, foreign r/id/anchor/element, quote styles | Only qualified id presence suppresses a local reference. Exact retained bytes. | Literal r:id, nonempty-value check, value decode or foreign-id suppression. |
| C3 | Two rich records, flat sections, main/header/footer same rId with different targets, admitted body/header textbox | Each edge resolves through its own actual OPC owner. Anchor unchanged despite valid existing id remapping. | Main-part relationship lookup, external-mode/type requirement or owner guessing. |
| C4 | Missing/unresolved/wrong/internal edges and malformed/duplicate attributes | Same old admission/refusal and first error, direct scanner discriminator if the public route refuses. | New validation, suppressed old error or falsely claimed public admission. |
| C5 | Zero/one/two copies, outside/inside local anchors, retained unknown attrs/children, no-op/refusal | Existing local first-copy behavior and atomic bytes/live handles unchanged. | Collector-only false reservations, whole-element rewrite or copied owner loss. |

New tests go in the EXISTING field.rs tests module and its existing native lib test binary. This preserves all public consumer/owner coverage without compiling the large unchanged regression binary for each worker edit. Category remains regression. Existing integration_test::template_range_first_copy_keeps_its_bookmark_names126 and F32970 remain final union obligations, not removed or called locally executed. No new integration file/module/binary.

## Rejected alternatives

- Resolve external graph edges before deciding anchor semantics. Attribute presence is the selected rule and owner-specific graph policy remains separate.
- Decode id values through the generic value getter. Qualification needs the key only and value decoding could add a new refusal.
- Match literal r:id or skip all anchors. Both fail explicit namespace/local-positive controls.
- Re-serialize whole hyperlinks or modify the generic attribute getter. The two selected callers need only bounded byte edits.

## Test plan

The one test gate is regression. All new Source/runtime/mutants remain unexecuted. After approval and formal claim, use the ONE claimed worker tree and its exclusive target sequentially for tests-only Base RED then fixed GREEN. Archive actual Base source/profile/executable/output dependencies and wait/first-cause evidence BEFORE the fix. Preserve test bodies and expected values across the fix. Do not reuse Base target-current claims after rebuilding. Separate trees, if needed, each require their own target. Plan approval alone does not authorize Source before formal claim.

| Timing | Category | Test/command | Required observation |
|---|---|---|---|
| local | regression | field::tests::relationship_hyperlink_reference_inventory_uses_qualified_id_presence | Exact collector membership, aliases/foreign/empty/entity values, no false reservation. |
| local | regression | field::tests::relationship_hyperlink_rename_map_keeps_anchor_bytes | Forced-map patcher full bytes and independent local-positive edits. |
| local | regression | field::tests::hyperlink_anchor_guards_preserve_existing_attribute_errors | Actual old malformed/value/graph refusal versus valid raw preservation. |
| local | regression | field::tests::template_copies_preserve_relationship_hyperlink_anchors_in_each_owner | One bounded same-input public fixture through3template,2rich and flat combined routes, actual owner graphs, saved/reopened outputs, no-op/refusal/held controls. |
| local | scoped build/lint | Scoped cargo check -p rdocx --lib, conditional ONE existing lib no-run build, exact positive memberships, earned scoped fmt/clippy/prose/adapters under /verify --scoped F-X348 | Pinned Rust, --locked --offline --jobs2, stack8388608, actual semantic profile/artifact/child waits and source guards. No pyo3 test binary. |
| final union | integration/regression | Existing F331126 and F32970 asserting functions, whole integration/regression binaries plus sprint's existing seven sample outputs | Same unchanged expected vectors and local first-copy semantics, actual final source. |
| final union | binding/risk | Installed Python legacy/grammar1 on the same external/local fixture, existing Source/Field refusal/accounting riders, /verify --full, hash49 and three-host SemVer/F321 | Actual installed binding and declared integrated gate, no native Word navigation claim. |

Meaningful mutants, sequentially compiled and source-restored: omit collector guard, omit patcher guard, literal r:id check, empty-as-absent, require external resolved edge/type, suppress foreign/unqualified id, disable all local renames. Each needs a named semantic assertion kill with positive setup/control, actual build/exit and restoration hash. An equivalent or unsupported mutant is reported honestly, not counted killed. No new quota or whole-suite per-worker repeat. Existing normative errors and unsupported placements remain exact.

## HLD impact

- docs/hld/10-bindings-spec.md, current native template paragraph2955-3013 and rich merge paragraph2893-2915. State qualified-id preservation and no-id local remapping with actual OPC ownership.
- docs/hld/04-opc-and-packaging.md, current first-copy reference paragraph2248-2269 currently says every hyperlink anchor follows the copy. Make that conditional on no qualified relationship id. Package owner/serialization185-201 stays unchanged.
- docs/hld/14-development-backlog.md, F348 body alignment removes the unsupported external-fragment explanation and states exact qualified-id presence. SizeS, dependencyF331 and regression gate unchanged.

HLD14 intent aligns during this design. Mechanism edits in HLD04/HLD10 occur with implementation before verification. No changelog or claim that this draft's behavior already ships.

## Risk routing

Parser/serializer: HLD04 package relationship owner and preservation clauses plus HLD06 sequence rule, preserve lexical attrs and child order, exact offset edits. Shared semantic consumer: same input through actual template/rich/flat routes and companion owners. Grammar/compatibility: conditional qualified-attribute presence, zero/one/many copies, malformed graph atomicity/control. Public behavioral change: anchor preservation repair with no signature/type addition, final SemVer union/F321 retains actual delta. External compatibility source pinned to official SDK3.0.1 and Microsoft primary attribute clause, no native execution inferred. Source/Field accounting riders remain final integrated union, do not increase allowances or borrow another owner/field credit. No layout/font/unit/new trait/module/dependency/binding surface.

## Hash harness

Expected unchanged for the existing49entries and existing seven samples. Do not re-record the immutable baseline. An actual unexpected delta blocks acceptance and must be explained against F348 before any adoption. No current output comparison is claimed.

## Implementation checklist

- [ ] Re-pin actual done F331 source and approved claim Base, register exact source/config and the worker-exclusive target before Cargo.
- [ ] Base compile and semantic RED, independent local controls GREEN.
- [ ] Add the private shared local-anchor projection to both collector and patcher, preserving the original anchor-validation boundary and unchanged generic decoder.
- [ ] Actual fixed route/namespace/owner/lexical/atomicity assertions and meaningful mutants, restored hashes.
- [ ] Bounded HLD04/HLD10 edits, earned scoped checks, hash delta explanation if any, no rerecord.
- [ ] Independent contract review and code microscope until0D0S0N, required prepare/integration workflow.

## Contract closure

Source tracing proves the two unconditional current anchor paths and existing Relationship namespace resolver. Revision2 corrected id-value decoding. Revision3 additionally preserves the original anchor-validation boundary through the shared local-anchor projection, so a secondary presence scan cannot add or suppress old attribute errors. This is a normal draft refinement, not a newly confirmed product finding. Historical Q60 confirms already registered scope. Primary precedence clause selects exact qualified-id-presence rule, not a new owner relationship validator. No compiled Base/fix, product GREEN, mutational execution or final verification in this read-only checkpoint. Different-author semantic contract closure, plan approval and formal claim are the remaining execution prerequisites. No new public API or shipping file proposed. Old revision1 SHA253311f681b6738c7c49554b9047cf332e726c19fa74292d47f372faedf2c030 and original evidence/manifest remain intact.

## Open questions

| ID | Affected rows | INT decision | Status/provenance |
|---|---|---|---|
| Q-F348-1 | A1,A3,A4 | Qualified relationship-id presence, no graph-resolution/type/external-mode condition. | Resolved by INT on2026-11-16 under the standing user ruling to adopt recommendations. Existing primary clause rechecked, no Word execution. |
| Q-F348-2 | A3,A4,A7 | Empty id remains present, existing malformed/graph first errors remain. No new admission or id-value decoding. | Same standing ruling, actual unchanged errors still need the planned regressions. |
| Q-F348-3 | A2,A5,A6 | Preserve current no-id local first-copy/instruction and lexical byte policy, with existing import-id/closure attribution. | Same standing ruling, current F331 ancestor/source inspected. |
| Q-F348-4 | A1,A4 | Correct the external-fragment explanation to relationship precedence. Do not claim native navigation. | Same ruling and rechecked Microsoft primary sources above. |

No product choice is awaiting the user. Independent contract assessment is clean. All Base/fix/mutant/scoped evidence and final riders remain pending. This normal revision is not self-approval.

## INT contract adoption

Approved2026-11-16 after actual independent Source-nonauthor report1d9b5328c90320a20289997e60f8a06635a92b7d088007343f74ae6b2f56e922,0defects/0smells/0nitpicks. Root fully read the report and independently authenticated the complete120996file/43048064148byte wave plus four reports atc9486fd1 before ending that review freeze. Q-F348-1 through4 retain the standing INT-adopted decisions. Actual F331 completion and71b2cb7d ancestry rechecked at adoption. Formal claim, Base semantic RED, fixed GREEN, meaningful mutants, earned scoped checks and independent code microscope remain required. No implementation or output result follows from approval.


## Microscope1 remediation, Q-S961-INT-115

Actual independent report c68fde0cfd2260da431dff00c30fe61e4bb6a4d5062d33845de29b475dcd0ead finds1defect/0smells/0nitpicks, limited to the promised copied-note/comment regression gap. INT adopts D1 under the standing ruling. Existing shared companion controls remain intact. A bounded actual public rich-fragment copy schedule must reach both copied companion identity/relationship remaps and independently assert renamed local reference, preserved relationship anchor, owning relationship target/type/mode, retained payload and saved/reopened graph. Actual old-product RED and fixed GREEN are required for that discriminator, with setup failure never counted as RED. Tests remain in existing field.rs carrier and product helper/getter/callers stay frozen during the tests-only amendment. The original approved scope and A1/A4/A5/A7 remain binding. No new API, graph admission, quota, provider completion or final gate waiver is authorized. Supported mutations, earned scoped gates and a clean independent next microscope remain due.


## Copied-fixture qualification escalation, Q125

Actual independent escalation after Base4/Base5 finds a separate ordinary comment namespace-lifetime defect, now F382/Q-S961-INT-125. Preserve both failed attempts as unqualified, with fixed Source actually restored. The root-only Relationship declaration is valid input and must remain a F382 predecessor witness. It is not repaired or waived here.

A distinct F348 tests-only author phase may isolate its anchor invariant using a correctly namespace-closed local Relationship declaration on the copied comment/hyperlink. Every qualified relationship ID, source/own target/type/mode, two-link order/child payload, physical comment markers/definition, note/comment saved/reopened and held-state assertion stays intact. Keep the original20legs and first3functions unchanged. Do not fix comment serialization, use local-name identity, drop comments or relax expected anchors/graphs. A new Source assessment and separately granted bounded fixed-source premise check must retain actual generated donor/saved/reopened comment bytes and qualify all these premises before any further old/fixed batch. A passing fixed premise check alone supplies neither copied-anchor RED nor all4final GREEN. Actual old31anchor-only and restored fixed all4, supported mutants/scoped gates and independent clean next product microscope remain binding. If no valid isolated witness qualifies, retain the block and resolve the genuine provider rather than guessing another patch. F382 and all full final debt remain mandatory for S96.1 acceptance.
