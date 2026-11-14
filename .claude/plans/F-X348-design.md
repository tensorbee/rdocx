# F-X348, Preserve relationship-based hyperlink anchors in copies

**Status**: draft
**Sprint**: S96.1
**Size**: S
**Depends on**: F-X331
**Test gate**: regression

Normal design revision2 copied into the canonical plan by INT after complete reading. It remains draft with no approval, source prototype, implementation or independent-review claim. No product or Cargo change in this drafting phase. F331 actual LOCAL completion891151da is provided by INT and current canonical product is source-authenticated below. The designer cannot independently review this story later.

## Problem

The current collector records every qualified Word hyperlink anchor as a local bookmark reference, and the patcher rewrites it whenever a copied definition has a rename. A hyperlink carrying a qualified relationship id must keep its anchor unchanged. This affects template range copies and rich merge records, not only the newer first-copy template rule. Q-S961-INT-60 registered the existing fault as F348. Local hyperlinks without a qualified relationship id must retain all F331 first-copy and later-copy remapping semantics.

No s961-f348-design-1 custody folder exists. No HANDOVER.md exists in the combined s961-f331-f333-design-1 custody folder either. Its preserved F-X331-design.md:112/299/308 and contract-pass-3.md:72 provide historical Q-F331-4 observations, later routed by pass4 and canonical F331. They are not current runtime evidence or authority for a rejected F333 candidate. No held worktree was read.

## Spec reference

- docs/hld/10-bindings-spec.md:2912-2948, Native Word template rendering paragraph, actual owner-contained grammar, first iteration bookmark retention, later names, external HYPERLINK instruction target and three Native routes.
- docs/hld/10-bindings-spec.md:2857-2875, advanced merge paragraph, mail_merge_rich, mail_merge_sections_rich, independent record relationship/part allocation and atomic refusal.
- docs/hld/04-opc-and-packaging.md:185-193, package relationship identity and owner-sorted relationship serialization, preserved external target/mode.
- Microsoft SDK3.0.1 Hyperlink remarks, ISO29500 first-edition hyperlink example, https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.hyperlink?view=openxml-3.0.1, target is selected through the associated relationship.
- Microsoft MS-OE376 section3.1.3.1.3 hyperlink, anchor/id attribute clauses, https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oe376/54a4ddbd-7262-47f3-8c94-56d2a7fd5e55, retrieved2026-11-14. Exact id precedence sentence: "If the id attribute exists, it shall supersede the value in the anchor attribute." No condition is stated on external mode, relationship type, nonempty value or successful target resolution. This primary clause is for the extended Ruby hyperlink model and is used for its explicit shared attribute semantics, not as a changed parent-placement claim for ordinary hyperlinks.

The old Q60 explanation that anchor necessarily names an external fragment is not established by that primary source. Correct justification: relationship id takes precedence and the anchor is not an active same-document local reference. Preserve it without asserting native navigation to a fragment or a Word test that never ran.

## Approach

Two existing semantic call sites in crates/rdocx/src/field.rs, plus one private semantic attribute-presence helper with those two actual callers, no public/internal carrier or module:

1. collect_body_reference_values:15054 currently pushes anchor unconditionally. Require !hyperlink_has_relationship_id(element,resolver)? before collecting a Word anchor from a Word hyperlink.
2. collect_body_reference_edits:15789 currently adds an anchor edit unconditionally. Apply the same guard before add_identity_attribute_edit. Keep the existing raw byte-range edit mechanism.

Candidate exact private signature: fn hyperlink_has_relationship_id(element: &BytesStart<'_>, resolver: &NamespaceResolver) -> Result<bool>. Iterate actual element.attributes(), propagate existing syntactic attribute parse errors through the established XML error type, resolve_attribute(attribute.key), and test namespace_matches(&namespace,R_NS) plus local==b"id". Return true on qualified presence, regardless of its value, false when absent. This helper owns namespace qualification and presence semantics shared by collector and patcher, rather than forwarding to a value decoder. Do not change the generic resolved_element_attribute used by instruction/bookmark consumers.

The generic resolved_element_attribute at15256-15280 decodes/unescapes a value, which is unnecessary for this predicate and could create a new refusal dependency. Do not call it for relationship-id presence. A valid entity-spelled id remains present without decoding it here, and all original lexical bytes survive. Existing complete XML ingress/admission and namespace declaration decoding stay authoritative. This does not admit malformed XML or promise invalid-entity preservation on unsupported ingress. Test actual valid entity-spelled values and malformed/duplicate syntactic controls through their existing admitted/refused routes, recording actual first-cause behavior before claiming unchanged errors. No graph/type/value lookup or external fetch is added.

Use the existing namespace resolver and namespace_matches(R_NS) URI predicate. The local name r:id is insufficient: a different prefix bound to the relationship namespace counts, a literal r rebound to foreign URI does not, and an unqualified id is not a relationship id. The element itself must resolve to the existing recognized Word namespace. The anchor must also resolve to Word. A foreign element or foreign anchor keeps the existing behavior. The concrete helper is justified by the two current callers and its actual qualification/presence branches, with no generic projection abstraction.

Presence is the complete patch predicate. A qualified relationship-id attribute with empty value is still specified. A missing, unresolved, wrong-type or internal graph edge does not become permission to rewrite its anchor locally. Preserve existing admission/refusal independently, adding no graph validation, target lookup or mode inference to these two routines. This avoids erroneously borrowing a same-named id from a main-document relationship table while copying a header, footer or drawing story. Actual external-target evidence must nevertheless resolve the id through the hyperlink's physical owning part, using that part's own .rels before and after relocation. Relationships are not global by id.

No relationship is removed, created, fetched or retargeted by this story. Existing fragment import may allocate a new r:id as before. Compare its edge by normalized owner+type+target+mode and actual remapped id, not by spelling alone. Anchor and every other retained attribute keep exact lexical bytes under this repair. Local no-id anchors still change only their value range when appropriate. Keep quotes, order, entity spellings, namespace declarations, tooltip/docLocation/history/tgtFrame, unknown attributes, mixed child content and all unrelated bytes. No whole element reserialization.

## Current consumers and ownership

| Execution path | Current source route | Required owner evidence |
|---|---|---|
| Template legacy render_template, grammar1 render_template_versioned and formatter render_template_with_formatter | template.rs:1950-2040 repeated selection, first_copy, imported fragment. field.rs:6762 allocation,6790-6805 copied story patching | actual range source owner, scoped source ledger and first-copy/local behavior |
| Rich per-record mail_merge_rich and combined mail_merge_sections_rich | field.rs:5159/5205, remap_rich_body_content:7582, remap_body_identities:14815 | record-scoped copied body and relationships, later records must not rename external anchors |
| Flat combined mail_merge_sections | field.rs:5133 later candidate remap_body_identities | affected common utility, retain local behavior and relationship-based anchor |
| Header/footer copied story | allocate_copied_story:7661, patch_story_bookmark_names:7638 and remap_rich_record_companions:7699 | its own part .rels, including same rId with different main/header/footer targets |
| Body/table-cell/text-box payload | same namespace-aware body XML scanner visits nested qualified hyperlink elements | main-body or related owning part, not an invented separate textbox relationship part |
| Note/comment companions | field.rs:6820 and later companion identity patching | actual copied note/comment owner .rels and shared-vs-copied policy, no change to import closure |
| Direct fragment freshen/append | freshen_content_fragment_identities:15488 reaches same collector/patcher | existing identity/link migration control, no added admission surface |
| Non-copy field references | F331 reference_instruction_target and field slots | unchanged local/targeted HYPERLINK instruction distinction |

Physical ownership follows the containing OPC part. A text box in a header uses the header relationship table, and a body text box uses the document table. Do not derive relationship ownership from hyperlink prefix, bookmark spelling, or rId coincidence. F338's template-textbox feature remains separately owned. Here test existing admitted text-box copy payload and retain existing refusal for currently unsupported active template markers. Do not widen grammar to make a fixture pass.

## Acceptance criteria

A1 qualified Word hyperlink plus qualified relationship id retains its qualified Word anchor byte-for-byte through every existing copy route, including later copies/records where a same-spelled local bookmark is renamed. Body/header/footer anchors can deliberately share a spelling with a local bookmark to prove no name-only match.
A2 qualified Word hyperlink without relationship id remains a local reference: first template copy keeps globally unique local names, later copies rename target and anchor consistently. pre-existing duplicate-name policy remains exactly F331. Rich record identity renames remain unchanged. Include local anchors before/inside/after selected ranges and links into/out of related copied stories.
A3 namespace controls: Word and relationship aliases, foreign-rebound r prefix, foreign id, unqualified id, foreign anchor, foreign hyperlink, valid entity-spelled relationship id retained without value decoding here, and the existing decoded Word anchor selection, single/double quotes. Only a genuinely qualified relationship id suppresses local rewriting. The negative foreign-id controls still rename their Word anchor. Empty qualified id is preserved rather than treated as absent.
A4 owner graph controls: same rId used by main/header/footer for three distinct external targets, body/header text boxes, correctly copied relationship remap, external URL containing fragment, external DOCX target, internal edge, missing id, missing relationship, unresolved relationship and wrong-type edge. Last four preserve the existing graph admission/refusal and add no validation. If an existing public route refuses a malformed graph before remapping, record that actual refusal and test the bounded scanner separately, without claiming public admission. No network or native application used.
A5 preserve full relationship-based hyperlink lexical start tag and anchor bytes, plus unknown child/raw payload and unaffected parts. Other identity edits still occur as before. XML namespace scopes and schema child order remain valid. Do not normalize unrelated anchors just because their semantic decoded value matches.
A6 original F331126-case asserting test and exact44 F329 binding repins remain satisfied. Add a bounded matrix in existing regression_test.rs and focused field.rs unit tests, no new integration file. Historical original F331 Base/fixed or mutant evidence may only be reused with exact unchanged assertion/source applicability. Do not claim historical candidates run on this fix.
A7 no-op/refused transaction leaves template/document bytes and live handles unchanged. Match selected anchor values, output local references, actual per-owner relationship target/mode and unchanged children independently rather than testing absence of a bad substring alone.

## Test plan

No new tests or prototype executed in this phase. First create separately owned Base/fix scratch exports with explicit cwd/manifest and exclusive targets only after a source lease. Add the same actual test to both. Base must compile and fail the external-id anchor preservation assertion on a later copy while local controls pass, then fixed must pass. The collector and patcher need separate discriminators: collector-only guard must prevent false bookmark-reference inventory/reservation effects, and patcher-only guard must block a forced rename map in direct unit tests.

Local tests: focused collector/patcher table for exact qualified-id presence, one multi-owner public fixture through three Native template routes and two rich routes, the actual flat combined route control, original F331126 test and relevant first-copy/template region helper assertions. Use full actual per-route outcomes, not aggregate zero. Validate raw XML and each relationship owner in saved and reopened outputs. Add Python template legacy/grammar1 same-input check to the integrated binding rider, no new Python API. CLI and WASM have no corresponding new template/rich surface.

Meaningful mutants: omit collector guard, omit patcher guard, detect literal r:id instead of qualified namespace, treat empty id as absent, require external relationship lookup/type before suppression, suppress anchors for any foreign/unqualified id, disable local remapping wholesale. Each compiles and fails a named semantic assertion, restored sequentially with exact source hashes. Where a graph-specific public fixture is refused by existing policy, use the direct scanner discriminator without inventing an admitted route.

Scoped fmt/clippy/prose/adapters and required unique regression checks follow actual change. Reserve unaffected full test binaries, whole workspace suites and the final risk union for integrated verification. Final hash49 comparison and seven sample outputs remain required with unchanged expectation, never baseline rerecord. No native Word navigation, schema-validator application or final/source campaign is claimed by this draft.

## HLD impact

Update docs/hld/10-bindings-spec.md Native template paragraph at2912-2948 beside the existing local first-copy rule and advanced merge paragraph at2857-2875: qualified relationship-id hyperlinks preserve anchor while only no-id local anchors follow rename maps. Explain namespace identity and actual owning part, with no claim that anchor necessarily selects an external fragment. The main local name and external HYPERLINK field-slot rules remain. HLD04 package identity/serialization already gives the invariant and needs no behavior change. HLD14 story remains same feature and sizeS, no new outside intake.

## Risk routing

Parser/serializer: HLD04 package relationship owner and preservation clauses plus HLD06 sequence rule, preserve lexical attrs and child order, exact offset edits. Shared semantic consumer: same input through actual template/rich/flat routes and companion owners. Grammar/compatibility: conditional qualified-attribute presence, zero/one/many copies, malformed graph atomicity/control. Public behavioral change: anchor preservation repair with no signature/type addition, final SemVer union/F321 retains actual delta. External compatibility source pinned to official SDK3.0.1 and Microsoft primary attribute clause, no native execution inferred. Source/Field accounting riders remain final integrated union, do not increase allowances or borrow another owner/field credit. No layout/font/unit/new trait/module/dependency/binding surface.

## Implementation checklist

- [ ] Re-pin actual done F331 source and claim Base, register exact source/config and two exclusive scratch targets before Cargo.
- [ ] Base compile and semantic RED, independent local controls GREEN.
- [ ] Add the private namespace-aware presence helper and same guard to both collector and patcher, keeping the generic value decoder unchanged.
- [ ] Actual fixed route/namespace/owner/lexical/atomicity assertions and meaningful mutants, restored hashes.
- [ ] Bounded HLD10 edits, earned scoped checks, hash delta explanation if any, no rerecord.
- [ ] Independent contract review and code microscope until0D0S0N, required prepare/integration workflow.

## Contract closure

Source tracing proves the two unconditional current anchor paths and existing Relationship namespace resolver. Revision2 corrects the initial proposed decoder-based guard to a presence-only semantic helper. This is a normal draft refinement, not a newly confirmed product finding. Historical Q60 confirms already registered scope. Primary precedence clause selects exact qualified-id-presence rule, not a new owner relationship validator. No compiled Base/fix, product GREEN, mutational execution or final verification in this read-only checkpoint. Source prototype lease is the remaining execution prerequisite. No new public API or shipping file proposed. Old revision1 SHA253311f681b6738c7c49554b9047cf332e726c19fa74292d47f372faedf2c030 and original evidence/manifest remain intact.

## Open questions

Q1 whether to condition on graph resolution: recommend no, qualified attribute presence is unconditional primary precedence. Actual external graph claims remain owner-resolved tests. Q2 malformed/empty id: preserve attribute and existing graph admission/refusal, no new local rewrite or validation. Q3 compatibility: keep exact no-id local remap/current first-copy and instruction-slot behavior, preserve other attrs raw. Q4 old external-fragment explanation: correct prose to relationship precedence, no native navigation claim. All recommendations are candidate consequences under INT standing rulings, not self-approval.
