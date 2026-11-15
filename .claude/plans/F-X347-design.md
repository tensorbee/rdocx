# F-X347, Keep settings group children in the Word namespace

**Status**: draft
**Sprint**: S96.1
**Size**: S
**Depends on**: F-X340
**Test gate**: regression

Private revision 2 mechanism proposal by Codex agent `/root/contract_337`, derived from the pinned canonical draft. This complete candidate supersedes the r1 mechanism and stale provider-readiness text only in private. The canonical draft and original evidence remain untouched. No prototype, semantic execution, independent verdict, API approval or fixed GREEN is claimed. The designer cannot independently review this contract.

## Problem

settings.rs:3222 rewrite_group_children and :3327 rewrite_child_in_raw insert generated fixed-prefix w children beneath an existing group start tag. They calculate that group's scope for selecting existing children, but do not qualify the generated fragment for that scope. If a qualified Word group binds w to a foreign URI, new modeled children and their w attributes land in the foreign namespace. In-memory getters can succeed before save, while reopened values disappear. The registered Q-S961-INT-59 is F347, not a new finding.

Original F340 review Outside1:315-350 gives actual FV1 document-variable loss and FV2 mail-merge mainDocumentType/dataType loss. The original settings root remains Word under ns0 while the group's xmlns:w is foreign. This distinction matters: do not rename or rewrite the group's retained start tag merely to force a fixed outer prefix. F340 handles generated Native placement in recipient/settings/bibliography publishers, while this lower group writer needs its own repair.

## Spec reference

- docs/hld/14-development-backlog.md F-X347 heading, Q-S961-INT-59: all rewritten settings groups under a rebinding start tag, retain producer children, actual variables/mail merge/other groups, dependencyF340 and regression gate.
- docs/hld/10-bindings-spec.md:1699-1710, native settings borrowed readers, staged setters/selective removals, stable variable/compatibility keys, malformed or duplicate refusal without package mutation.
- docs/hld/10-bindings-spec.md:2886-2903, Native/Python mail-merge package authoring graph, values and no external fetch, unchanged WASM/CLI surface.
- docs/hld/04-opc-and-packaging.md:42-60, preserved namespace scopes, repeated producer values and unrelated parts, staged publication and no-op retained source.
- Current approved .claude/plans/F-X340-design.md, A13-A16 and outside finding1: retained producer declarations survive, actual namespace identity not prefix coincidence, FW2/FV2 deliberately pending F347. F340 is now actually LOCAL complete, with final riders still pending.

## Dependency readiness

Current docs/sprints/BACKLOG.md:922 lists F340 done and :929 lists F347 pending. INT reports F340 source integration 2ca7ce3b and LOCAL checkpoint 7090e485. That resolves the historical provider implementation blocker, not F347 design approval, claim or proof. Current settings and numbering sources remain exactly the r1 pins, while Native document/field sources have changed since r1. SOURCE-PINS.json authenticates this actual snapshot. Re-pin all actual source/config inputs again at any authorized prototype or implementation, preserving current F334/Q88, F331, F337, F340 and later integrated repairs. No old full prototype file overwrite or retired target reuse.

Historical F340 contract1 describes actual probe observations, saved wrong-namespace elements and reopened missing values. Retained r2-proto-probe.log contains FW2/FV2 residual outputs. R1 inspected those source/log records. R2 reused that attributed observation and reread the original contract without compiling, invoking a library or making a new Base/fix execution. Current defect applicability is source-traced, not a current product GREEN. No dependencies on a retired Cargo target are introduced.

## Approach

Smallest existing-file shipping change in crates/rdocx-oxml/src/settings.rs, tests in its current module and existing Native integration/regression entrypoints. Use existing word_prefixes_at(start,inherited) (:numbering658) at each actual group root. It decodes local namespace declarations, removes shadowed inherited mappings and retains bare prefix entries only for Word bindings. namespace_bindings (:650) can inspect URI maps where needed. Default namespaces affect elements, not unqualified attributes.

Add one private semantic helper in existing settings.rs, proposed exact signature:

```rust
fn close_settings_group_children<'a>(
    children: &'a [u8],
    group_start: &BytesStart<'_>,
) -> Result<std::borrow::Cow<'a, [u8]>>
```

The two real consumers are rewrite_group_children:3222 and rewrite_child_in_raw:3327. Each receives only fresh typed-generator replacement bytes or the empty removal slice, as the consumer table proves. This is a transformation of generated content for its actual retained group destination, with no public API, flag or generic fragment normalizer.

R2 corrects an important r1 scope assumption. Both parents, rewrite_group_setting:3140 and rewrite_group_child:3297, finish through rewrite_ordered_child:3446. Its root Start and Empty branches call ensure_fixed_word_prefix:3590 before publication. Successful final output therefore has root w bound to Word, even if original source used only an alias/default namespace and lacked w. A retained group's LOCAL xmlns:w can shadow that guaranteed final binding. Missing local w alone does not require child declarations. Do not classify the eventual root declaration as already present in the original input or change matching scopes using it. This is a checked final-publication invariant of these two private callers only.

Proposed algorithm:

1. Empty children return borrowed immediately. For nonempty children, determine the effective final w binding at the actual group Start or Empty event using word_prefixes_at with the final-root Word binding as the inherited seed. Preserve the original inherited_prefixes computation separately for selecting existing modeled children. The final seed is justified only because both concrete callers run the checked outer root writer after group rebuilding. A comment at the helper and both calls must name that invariant. No earlier root preflight is added.
2. If the group's local declarations leave w bound to Word, borrow children unchanged. This includes alias/default original roots lacking w, local correct w, and no local declaration. An explicit group binding of w to another URI requires child-local closure. Compare decoded namespace URI identity through existing word_prefixes_at, not raw strings. Original namespace readers and their malformed/duplicate policy remain authoritative, with no new general validation.
3. For a shadowing group, read only the fresh generated fragment with quick_xml, keeping top-level depth. Each top-level generated w child must bind w to Word locally before placement, thereby qualifying its w attributes and nested generated elements. Reuse ensure_fixed_word_prefix on the generated top-level BytesStart. Preserve an already correct local declaration and retain its raw spelling. Refuse an explicit conflicting declaration rather than overwrite it. Current typed producers never emit namespace attributes, so that fault is a private precondition control, not a newly observed public failure.
4. Preserve every generated byte except the needed top-level declaration additions. Reuse the existing event writer with unchanged raw BytesStart attribute payload, never decode/reconstruct value attributes. Top-level Empty and Start roots each get their own declaration, nested children inherit. Assert exact byte identity outside those insertions. Returning a Cow avoids an extra fragment copy when no insertion is needed.
5. Both consumers compute the qualified replacement once after the existing group-root scope calculation, before any use of that replacement. Add the same calculation to the actual Empty-root insertion branches. Use that one slice at all existing insertion points. Keep each removal-only branch, repeated-group policy, ordering, old child selection and unknown-event transport unchanged. No blanket changes to rewrite_ordered_child, OfficeMath or root prefixes.

The physical group start, alias/default spelling, foreign xmlns:w and producer attributes remain unchanged. A retained ns0:docVars with local foreign w keeps that binding while its generated w:docVar receives a local Word binding. Fresh groups and correctly bound groups gain no extra child declarations. Root-conflicting w still refuses through the old outer writer, after its old preceding group work. Do not move that refusal ahead of earlier raw/group parsing failures. Malformed or unproved raw fragments do not acquire a new accepted route.

A retained child can spell exactly the same `<w:docVar xmlns:w="..." .../>` as a generated child. XML syntax, bytes, a namespace declaration, successful parsing or equality to generated output does not prove origin. The helper is never invoked on captured producer children, arbitrary source_xml, dataSource/headerSource/odso payloads or raw fragments. Its proof is the call graph from the exact typed writers listed below. Modeled children intentionally replaced by those setters keep their existing canonical replacement behavior, while unselected producer bytes retain their existing preservation boundary.

## Consumer map

| Owner and operations | Existing child pipeline | Required namespace behavior |
|---|---|---|
| docVars, set_document_variable/remove_document_variable | rewrite_group_list1666 -> write_document_variables3029 -> rewrite_group_setting3140 -> rewrite_group_children3222 | all emitted docVar elements and qualified name/val attrs resolve Word, retained foreign/unknown children intact |
| compat, set/remove compatibility setting | same list pipeline with write_compatibility_settings3040 | compatSetting name/uri/val attrs and element Word under each group's current scope |
| compat toggles, set/remove_compatibility_option1696/1723 | rewrite_group_child3297 -> rewrite_child_in_raw3327, COMPAT_ORDER | true/false and removal maintain schema order and qualification |
| mailMerge set_mail_merge1401 | mail_merge_children3071 -> rewrite_group_child per member, MAIL_MERGE_ORDER | mainDocumentType/dataType/text/toggle/numeric modeled members and val attrs all Word |
| mailMerge remove_mail_merge1430 | empty-child rewrite, retain group when opaque producer children remain | no new declarations for removal, opaque dataSource/headerSource/odso and unknown children preserve namespace and lexical bytes |
| fresh CT_Settings serialization/wrap_group3053 and new missing group | canonical root path | unchanged canonical bytes, no redundant child declarations |
| scalar settings and OfficeMath | rewrite_ordered_child and separate existing qualified writer policy | unaffected, no new blanket namespace rewrite |

The list covers every call to both group child writers. Native F340 separately emits richer mailMerge descendants and relationships. Under composition, retained producer odso/dataSource/headerSource children keep exact raw scope. Do not strip existing producer declarations to make a namespace-count assertion pass. Existing APIs may replace all MODELED docVar/compatSetting children, so those generated bytes retain their established canonical policy. The preservation promise is exact untouched opaque/foreign members and unchanged original source on no-op, not a new guarantee of preserving lexical attributes on modeled children already intentionally rebuilt by setters.

## Public behavior and state transitions

No new public Rust/Python method/type/default/numeric rule, no module/file/dependency/flag. Existing Native document_variable/set/remove and compatibility APIs retain signatures and key semantics. Getter after edit and getter after save/reopen must agree for the adopted supported group cases. Native Document::set_document_variable at49600 and set_compatibility_setting49642 stage settings_mutation_candidate before commit. Compatibility option uses stage_settings_mutation closure at49783, executed with its existing validation and commit ordering. No user formatter/callback API is added and no existing private mutation closure is repeated by the namespace helper.

Document::set_mail_merge_package atfield4664 validates graph/options, prepares candidate, lower model set_mail_merge updates group members, then Native F340 placement publishes recipient/odso/dataSource-related content. Save resolves settings through the actual relationship-owned settings_part_name (:document30016), not hardcoded word/settings.xml in product. Test alternate settings part location. Unknown parts/settings children and relationship target/mode stay untouched. No external source fetch.

No-op read/save uses retained source_xml unchanged. Set-to-same-value and selective removal retain their existing canonical modeled-member/no-op policy, distinguish this from byte-identical untouched save. Removal of missing value remains existing None/no mutation. Duplicate/malformed members retain existing refusal/diagnostics and transaction atomicity. Lower setter error behavior must not be strengthened or weakened by assumption: compare exact pre/post model/source on newly introduced helper failures and retain established Native transactional boundary. Do not introduce malformed generated bytes merely to manufacture a public error.

Intentional output repair: child-local Word declarations only under groups whose local w binding shadows the checked final Word root, correct reopened values instead of silent loss. No changes to canonical correctly bound settings outputs. Final SemVer union/F321 records behavioral repair, no release version selected by design.

## Behavior contracts and evidence

| Contract | Exact boundary | Evidence status |
|---|---|---|
| Generated closure | Actual retained group local scope against checked final-root binding, every top-level generated Word child, both element/attributes | Historical FV1/FV2/FW2, revised current Base/fix pending |
| Source preservation | Retain group prefix, foreign mapping and opaque children, do not rewrite root scope | Current two-helper source trace, actual byte assertions pending |
| Read/edit/reopen | Existing Native variables/compat/mailmerge values agree after reopen | Historical silent-loss reproduction, current composition pending |
| Refusal/no-op | Existing root-conflict and malformed refusal, empty removal and no-op behavior | Explicit controls required, no new root support or public API |

## Test matrix

| Combination | Decisive rows | Wrong implementation rejected |
|---|---|---|
| docVars/compat lists and individual mailmerge/compat children | A1-A3/A6 | Repair only one splice writer |
| Alias/default/group foreign w versus correct inherited w | A4 | Root-only scope, prefix spelling or redundant closure |
| Empty/Start-End groups, multiple children, insertion/removal | A5/A6 | First-child-only closure, order/preservation loss |
| Native staged setters, alternate settings part, reopen | A7/A8 | In-memory-only correctness, hardcoded part path |

## Acceptance criteria

A1 historicalFV1 exact alias Word settings/group with foreign group w: set ProbeVar, retained Kept variable survives, direct getters before save equal reopen after save, both qualified Word docVar elements/attrs. Update and removal from each key, empty string and escaped multibyte/quote/ampersand values, preserve unrelated children.
A2 actualF340 composition: historicalFV2/FW2 move from documented residual to qualified mainDocumentType/dataType/all modeled text/toggle/numeric members plus Native-generated dataSource/odso etc. set_mail_merge_package getter/snapshot/reopen agree, schema sequence begins with required mainDocumentType where authored required. Existing graph/source validation remains. Source outside package is not contacted.
A3 compatSetting and each CompatibilityOption variant use shared writer under group rebinding. Assert qualified child/attribute and exact val true/false/absent, zero/one/many modeled children, repeated-group policy and duplicate/malformed refusal. All variant loops assert actual outcomes, no undocumented approximate coverage count.
A4 matrix valid root prefixes w/alias/default, group same/alias/default Word namespaces, inherited correct w, local foreign w, no local w with original alias/default root lacking w, aliases to same Word, nested producer child rebindings, root xmlns URI character references, empty/self-closing/Start-End groups and group attrs with both quote kinds/entities. Root foreign-w existing refusal is separate, foreign same-local group is retained rather than treated as Word. Default namespace never qualifies an unprefixed val attribute.
A5 preserve exact group opening/closing bytes where existing writer retains them, foreign attributes/declarations, opaque and foreign child subtrees, comments/CDATA/PI/text as existing passthrough, unknown child order relative to existing schema slots, dataSource/headerSource/odso raw producer bytes, unaffected settings/package members and relationship graph. Only generated roots gain needed declarations. No forced outer w prefix or declaration removal.
A6 both private mutation pipelines, every schema insertion position and removal-only branch, empty modeled fragment no redundant declaration, parent correct binding and final-root-supplied w output unchanged without redundant child declarations, nested generated Word elements inherit exact root closure. Later sibling must not inherit namespace scope from a preceding self-closing group, preserving existing scope-isolation control.
A7 current public Native document variable, compatibility getter/update/remove/save paths and mailMerge package snapshot, relationship-owned alternate settings path, Python same-input settings/mailmerge binding rider. CLI/WASM do not gain surfaces. Actual before/after/current/reopened values and namespace resolver scans are independent assertions, not prefix-string matching. Existing private mutation closures execute once, refusal leaves Native document/package/live handles unchanged.
A8 no-op saves are exact retained-source byte comparisons, canonical good-input output stays identical,49hash baseline unchanged expected, no rerecord. Any actual sample delta must be isolated/declared/reviewed, not automatically promoted. No rendering/native Word execution promise.

## Test plan

A representative design prototype requires a separate explicit Source lease on this concrete proposal. Actual prototype proof and independent nonauthor contract review precede design approval and formal claim, with no approval-before-proof cycle. F340 is now LOCAL complete, but no F347 prototype or current composition has executed. Use actual current integrated sources, never the old custody prototype as shipping source. Authenticate explicit cwd/manifests/complete inputs/config and unique target per tree. Base tests compile and fail qualified namespace/reopen assertions for docVars/mailMerge/compat while correctly bound controls pass. Fixed same tests pass. Add lower tests in existing settings.rs module and Native asserting regression in existing regression_test.rs or existing integration_test.rs, no new test binary/file.

Concrete discriminating mutants: parent-root scope instead of group scope, skip qualification in list writer, skip qualification in single-child writer, treat any prefix named w as Word regardless URI, qualify elements but not w attrs via wrong prefix strategy, qualify only first generated sibling, hoist Word declaration onto group overwriting foreign w, emit redundant declaration under correct parent, namespace scope leak from self-closing sibling, drop unknown child/alter insertion order. Each must compile and fail a named semantic/preservation assertion. If an impossible generated fragment mutation cannot reach an actual caller, do not count it as a kill. Source/target restored sequentially with receipts. A mutation comparing namespace by URI identity is necessary, simple output prefix assertions are insufficient.

Local earned checks: focused group namespace table, current historicalFV1/FV2/FW2 repro assertions on actual provider composition, full CompatibilityOption loop, existing settings preservation/scope/sequence controls and relevant Native staged setters/mailmerge checks. Scoped fmt/clippy/prose/adapters after implementation. Reserve unaffected whole lower/Native/export binaries, workspace suites, Python/WASM/package/native/49hash final risk union for integrated acceptance. No private draft productGREEN or final verification asserted.

## HLD impact

Update docs/hld/10-bindings-spec.md:1699-1710 settings paragraph: generated group children/attributes use actual qualified Word namespace under local group rebinding, retained group prefix/foreign members remain, getters survive save/reopen. Update mail-merge package paragraph:2886-2903 with the same shared lower guarantee and existing atomic graph preservation. HLD04 namespace preservation/staged publication already specifies intent, no change required. HLD14F347 acceptance remains, provider metadata belongs INT.

## Risk routing

Parser/serializer: HLD04 preservation/qualified ownership and HLD06 sequence rules, exact opaque bytes plus qualified element AND attribute assertions, aliases/default/rebindings and malformed/refusal controls. Shared semantic consumers: lower settings and Native/Python getters/setters/save/reopen, both actual group writer branches and approvedF340 composition. Public behavior: silent-loss repair with no new signature, final SemVer union. Grammar/collection: zero/one/many, duplicate/malformed/repeated groups and empty/removal no-op. No new API/module/trait/generic/dependency/flag, no layout/fonts/unit or performance claim. ExternalWord/schema validator/native oracle remains pending integrated work, no inferred application acceptance from XML reopen.

## Implementation checklist

- [ ] Confirm recorded F340 LOCAL checkpoint and re-pin actual composition before claim, authenticate current shared lower settings source and own exclusive targets.
- [ ] Actual compiled BaseRED/fixedGREEN for variables/mailmerge/compat and both splice paths, good-bound controls unchanged.
- [ ] Add one semantic fragment-qualification helper in existing settings.rs, actual group local shadowing against the checked final-root guarantee, no outer canonical prefix rewrite.
- [ ] Qualified element/attr, source/foreign unknown order/no-op preservation, callback/staged-getter/save/reopen and removal controls.
- [ ] Meaningful compiled mutants and exact restore, no duplicate baseline repins.
- [ ] HLD10 bounded edits, earned scoped checks, independent contract/code microscope until0D0S0N, integrated final riders retained.

## Contract closure

Source inventory identifies exactly two generated group-splice helpers and all consumers. Q59 is already registered, historical observations retained and not reclassified as current execution. No code prototype, new BaseRED/fixedGREEN, mutant or gate ran here. F340 actual LOCAL completion is distinct from F347 readiness. F347 remains draft with all representative proof and independent approval pending. No truly new outside finding asserted.

## Open questions

Q1 recommend generated-child-local Word declarations only when the retained group locally shadows the final Word w binding. Absence of original root/group w alone gets no child declaration. Preserve retained aliases/defaults/foreign declarations. Q2 retain existing root conflicting-w refusal and modeled-child canonical replacement policy, do not force rewrite outer prefixes. Q3 preserve raw unknown members and exact no-op source, qualify generated members only. Q4 F340 is now actual LOCALdone, but current-source F347 composition, representative prototype and independent approval remain mandatory. No historical candidate becomes shipping source by adoption. These are concrete recommendations for INT, no selfapproval.

## R2 caller-origin, error and work closure

Fresh-fragment origin is a private precondition established by these actual calls, not a public admission rule:

| Family | Actual fresh producer and mutation | Actual destination and preservation |
|---|---|---|
| docVars | rewrite_group_list:1666 selects write_document_variables:3029 | rewrite_group_setting -> rewrite_group_children, fresh Empty docVar roots, escaped name/val |
| compatSetting | rewrite_group_list:1666 selects write_compatibility_settings:3040 | same list path, fresh Empty compatSetting roots, escaped name/uri/val |
| CompatibilityOption | set_compatibility_option:1696 calls write_toggle_setting:3580 | rewrite_group_child -> rewrite_child_in_raw, each COMPAT_ORDER key, remove uses empty bytes |
| mailMerge | set_mail_merge:1401 calls mail_merge_children:3071 | same single-child path for the 13 modeled members, absence/removal uses empty bytes |
| direct serialization | CT_Settings::to_xml:2163, canonical root at2176 | no new helper route, retained source returns clone unchanged, fresh wrappers already inherit canonical Word w |

The thirteen mailMerge names are mainDocumentType, linkToQuery, dataType, connectString, query, doNotSuppressBlankLines, destination, addressFieldName, mailSubject, mailAsAttachment, viewMergedData, activeRecord and checkErrors. Raw dataSource/headerSource/odso are not in that generated-member list. Native F340 separately handles richer package placement and its own namespace context. Both paths require current composition proof, without broadening the helper's origin domain.

The old root writer, decoder, reader and namespace errors remain in their present order. No earlier ensure_fixed_word_prefix is added to the retained settings root. Existing duplicate/malformed keys refuse by current policies. Private impossible generated-fragment fault controls must not be described as accepted public malformed-input behavior. Lower setters may update model fields before a later raw rewrite fails, so this plan promises the existing lower behavior only. Native settings_mutation_candidate:51247 and stage_settings_mutation:49783 own the actual staged package boundary, a closure executes once and commit follows success. Test live state/handles and actual alternate relationship-owned settings part after public refusal. No new callback API or retry.

settings.rs holds source_xml:551, records it on parse:828 and returns its clone at to_xml:2163. The group helpers accept byte slices and owned generated Vec values. They do not receive ScopedWordOperation, FieldXmlEmission, source identity, grants or budget parameters. This task cannot relabel generated bytes as Original Source, renew allowances, infer authority from a declaration or charge this work to a nonexistent disabled Field meter. Retained/source/fragment publication routes stay unchanged, including foreign/sticky/failure behavior in their actual upstream callers.

The proposed helper adds one group-local namespace inspection and, only for a shadowed destination, one linear generated-fragment pass plus a generated output buffer. Existing group and outer settings scans remain. Its additional output is exactly the sum of required declaration insertions across top-level generated roots. Use checked length arithmetic for any new preallocation, consistent with existing allocation/error conventions, with no padding or numerical quota change. The qualified Cow lives for one group rewrite and drops before the outer complete settings rewrite where possible. No cross-operation cache or extra complete source clone is introduced. This is a finite complexity proposal, not measured instrumentation, proof of free work or a change in Source/Field resource contracts. Actual allocation/error transport, exact output lengths and applicability to current Native publication must be proved in the separately authorized prototype before approval.

## R2 finite discriminating proof recipe

Use existing settings.rs tests for a table over docVars, compatSetting, compatibility-toggle and mailMerge list/member paths. For each family run zero/one/three generated children where admitted, Start-End and Empty group forms, root w/alias/default and group Word alias/default forms. Destination modes are local foreign w, local Word w, no local w under a root already binding w, and no local w under an original alias/default root lacking w. A namespace resolver must inspect expanded element AND attribute names after mutation. A literal prefix count alone is insufficient. The no-w alias/default cases must assert the outer writer's one root declaration and zero new child declarations. Local URI character references resolving exactly to Word are positive no-insertion controls.

Retain historical FV1 Kept/ProbeVar and FV2/FW2 fixtures verbatim. Assert getters, qualified saved XML, reopened values, schema sequence and relationship ownership in the actual current F340 composition. For 13 mailMerge members and every CompatibilityOption variant use asserting loops over the actual finite enum/member inventory, recording outcomes rather than inventing a coverage count. Test removal/absent replacements, later repeated groups receiving empty replacement and missing-group creation. Preserve the existing repeated/duplicate/malformed policy, including refusal where it already applies.

Producer-preservation twins must include an opaque retained Word child and foreign child with byte-identical declaration spelling to a fresh generated root. Inspect lexical bytes and physical parent position: neither raw twin may be routed through the helper. Include opaque unknown attributes with single/double quotes, ampersand/entity spellings, whitespace, comments, PI and CDATA under the existing passthrough policy. Explicitly test root-conflicting w plus a preceding earlier malformed group error to preserve old first-error order, and a standalone root-conflict refusal. Do not promise broad validation of inputs that current ingress admits as opaque.

Keep the original ten named mutant intents. Strengthen the redundant-declaration mutant with the original alias/default-no-w case. A mutant using original root scope without the group's local shadow must fail expanded-name assertions, while one treating any missing original w as requiring a child declaration must fail exact output. Add no extra count claims: each variant earns semantic credit only after actual compile, identified binary and named assertion failure. A private generated-conflict guard is a fault control rather than an unreachable shipping mutation kill.

Hard pending gates are the actual Base RED for current silent-loss fixtures and good controls, fixed output/reopen GREEN, both Empty/Start call paths, all fresh families, current Native F340 and retained/source boundary comparisons, meaningful mutants, exact source restore, checked allocation/error behavior and independent nonauthor contract review. No prototype, direct binary, native application, schema validator or runtime measurement ran in this read-only phase. Final suites, Python/WASM, 49-entry hash check, source union, Word/hosted CI/three-host SemVer and other applicable sprint riders remain the integrated gate. Never rerecord a baseline.

## INT revision2 draft disposition

The INT fully read HANDOVER618fffd9 and all176candidate lines, verified exact source/candidate pins and preserved the complete private phase in new custody. Adopt the concrete group-local shadowing mechanism for prototype consideration. Both actual caller chains supply final root w=Word through rewrite_ordered_child, so an original alias/default root missing w does not justify redundant child declarations. Actual caller-generated provenance remains mandatory, byte-identical retained twins stay outside this helper. Preserve old root-error order, original owner selection scopes and all A1-A8/source/unknown/staged/final gates.

This supersedes the original draft mechanism/readiness wording and fixes the prototype/approval sequencing text only. No Source or public API approval, runtime/GREEN or independent verdict is supplied. Actual current F340 provider composition, real Base/fixed/mutant/restoration/error/allocation proof and independent contract closure remain HARD pending. Plan stays draft, HLD10 remains the work list and all final riders/immutable49baseline remain.
