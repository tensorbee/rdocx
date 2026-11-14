# F-X347, Keep settings group children in the Word namespace

**Status**: draft
**Sprint**: S96.1
**Size**: S
**Depends on**: F-X340
**Test gate**: regression

Normal design drafted by Codex agent `/root/contract_337`, adopted as canonical draft by the INT after the full candidate and relevant handovers were read. The private phase wrote no product, Cargo, canonical status or commit. The INT supplies explicit machine-template tables below. Neither author may independently review this contract. No F-X347 prototype or fixed GREEN is claimed, and the draft remains unapproved.

## Problem

settings.rs:3222 rewrite_group_children and :3327 rewrite_child_in_raw insert generated fixed-prefix w children beneath an existing group start tag. They calculate that group's scope for selecting existing children, but do not qualify the generated fragment for that scope. If a qualified Word group binds w to a foreign URI, new modeled children and their w attributes land in the foreign namespace. In-memory getters can succeed before save, while reopened values disappear. The registered Q-S961-INT-59 is F347, not a new finding.

Original F340 review Outside1:315-350 gives actual FV1 document-variable loss and FV2 mail-merge mainDocumentType/dataType loss. The original settings root remains Word under ns0 while the group's xmlns:w is foreign. This distinction matters: do not rename or rewrite the group's retained start tag merely to force a fixed outer prefix. F340 handles generated Native placement in recipient/settings/bibliography publishers, while this lower group writer needs its own repair.

## Spec reference

- docs/hld/14-development-backlog.md F-X347 heading, Q-S961-INT-59: all rewritten settings groups under a rebinding start tag, retain producer children, actual variables/mail merge/other groups, dependencyF340 and regression gate.
- docs/hld/10-bindings-spec.md:1693-1706, native settings borrowed readers, staged setters/selective removals, stable variable/compatibility keys, malformed or duplicate refusal without package mutation.
- docs/hld/10-bindings-spec.md:2882-2901, Native/Python mail-merge package authoring graph, values and no external fetch, unchanged WASM/CLI surface.
- docs/hld/04-opc-and-packaging.md:42-60, preserved namespace scopes, repeated producer values and unrelated parts, staged publication and no-op retained source.
- Current approved .claude/plans/F-X340-design.md, A13-A16 and outside finding1: retained producer declarations survive, actual namespace identity not prefix coincidence, FW2/FV2 deliberately pending F347. This is an approved design provider, not implemented readiness.

## Dependency readiness

F340 is approved but BACKLOG pending and no actualdone implementation is available. Claim/start waits actual provider completion and checkpoint, then exact-source repin and current composition tests. Do not call the custody F334r3+F340r2 prototype an approved shipping provider. Source settings.rs sha6307bf5eeeb726b873f555d5099cfeab4fb25fa7d0d257ae048ed907bbebbfa1 is current. SOURCE-PINS.json records settings/numbering and relevant Native settings facade source, approved F340 plan and historical evidence.

Original F340 contract1 describes actual external observations, saved wrong-namespace elements and reopened missing values. Retained r2-proto-probe.log contains FW2/FV2 residual outputs. This drafting phase inspected those source/log records without compiling, invoking a library or making a new Base/fix execution. Current defect applicability is source-traced, not a current product GREEN. No dependencies on a retired Cargo target are introduced.

## Approach

Smallest existing-file shipping change in crates/rdocx-oxml/src/settings.rs, tests in its current module and existing Native integration/regression entrypoints. Use existing word_prefixes_at(start,inherited) (:numbering658) at each actual group root. It decodes local namespace declarations, removes shadowed inherited mappings and retains bare prefix entries only for Word bindings. namespace_bindings (:650) can inspect URI maps where needed. Default namespaces affect elements, not unqualified attributes.

Add private concrete helper, candidate signature:

fn close_settings_group_children<'a>(children: &'a [u8], group_prefixes: &[String]) -> Result<std::borrow::Cow<'a, [u8]>>

Two actual semantic consumers are rewrite_group_children and rewrite_child_in_raw. The helper borrows empty fragments and fragments beneath an effective w=>Word mapping. Otherwise scan only GENERATED replacement bytes with quick_xml and declare xmlns:w=Word on every generated top-level Word child that lacks its own correct w binding. A nested child inherits its generated root declaration, no repeated declarations per nested node. Multiple top-level children each need their own closure. Do not declare on a retained producer group or edit its foreign mapping. Reuse ensure_fixed_word_prefix on generated roots where applicable: it already detects conflicting explicit generated bindings, adds only missing declarations and uses exact URI identity. A conflicting explicit w binding in purported generated content remains a named error, never overwrite it silently. Current generated settings fragments do not author such a binding, and this is not a sanitizer for raw input.

Do not choose a namespace by matching a prefix spelling to a URI substring. Group aliases/default bindings remain exactly as imported. A group ns0:docVars with xmlns:w=foreign retains its ns0 name, foreign w declaration and unrelated attributes. Its newly generated w:docVar declares Word locally, qualifying both element and w:name/w:val. A Word default group with foreign w behaves the same. A correct effective w mapping returns existing generated bytes unchanged, preserving ordinary canonical output and F340 no-redundant-declaration contract. Missing w in group scope also requires closure for fixed-prefix generated children. A same-named foreign group is not a qualified Word owner and remains outside selection.

At rewrite_group_children, qualify modeled once after calculating prefixes from the actual group start/empty event, and use the qualified slice at each existing insertion point. At rewrite_child_in_raw, qualify replacement the same way and keep removal-only empty replacement borrowed. Do not qualify according to inherited settings-root scope alone, because the group can shadow it. Both functions keep existing matching logic for removing modeled children, unknown subtree copying, ordering, duplicate-group treatment and XML reader errors.

No fix in wrap_group/fresh generation is needed for this cause: freshly generated groups are under the existing canonical Word root. Missing source group creation via ensure_top_level_group and rewrite_group_setting already uses the root writer's fixed namespace policy. Keep ordinary root refusal when its reserved w binding itself conflicts, rather than widening this group-specific story into arbitrary root prefix rewrite. The accepted repro has foreign w at the GROUP with a valid normal root. Pin root conflict as an existing refusal control, not an unreported new bug.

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

No new public Rust/Python method/type/default/numeric rule, no module/file/dependency/flag. Existing Native document_variable/set/remove and compatibility APIs retain signatures and key semantics. Getter after edit and getter after save/reopen must agree for the adopted supported group cases. Native Document::set_document_variable at49569 and set_compatibility_setting49611 stage settings_mutation_candidate before commit. Compatibility option uses stage_settings_mutation closure at49752, executed with its existing validation and commit ordering. No user formatter/callback API is added and no existing private mutation closure is repeated by the namespace helper.

Document::set_mail_merge_package atfield4636 validates graph/options, prepares candidate, lower model set_mail_merge updates group members, then Native F340 placement publishes recipient/odso/dataSource-related content. Save resolves settings through the actual relationship-owned settings_part_name (:document30016), not hardcoded word/settings.xml in product. Test alternate settings part location. Unknown parts/settings children and relationship target/mode stay untouched. No external source fetch.

No-op read/save uses retained source_xml unchanged. Set-to-same-value and selective removal retain their existing canonical modeled-member/no-op policy, distinguish this from byte-identical untouched save. Removal of missing value remains existing None/no mutation. Duplicate/malformed members retain existing refusal/diagnostics and transaction atomicity. Lower setter error behavior must not be strengthened or weakened by assumption: compare exact pre/post model/source on newly introduced helper failures and retain established Native transactional boundary. Do not introduce malformed generated bytes merely to manufacture a public error.

Intentional output repair: child-local Word declarations only under group scopes missing or rebinding w, correct reopened values instead of silent loss. No changes to canonical correctly bound settings outputs. Final SemVer union/F321 records behavioral repair, no release version selected by design.

## Behavior contracts and evidence

| Contract | Exact boundary | Evidence status |
|---|---|---|
| Generated closure | Actual group scope, every top-level generated Word child, both element/attributes | Historical FV1/FV2/FW2, revised current Base/fix pending |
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
A4 matrix valid root prefixes w/alias/default, group same/alias/default Word namespaces, inherited correct w, local foreign w, local missing w, aliases to same Word, nested producer child rebindings, root xmlns URI character references, empty/self-closing/Start-End groups and group attrs with both quote kinds/entities. Root foreign-w existing refusal is separate, foreign same-local group is retained rather than treated as Word. Default namespace never qualifies an unprefixed val attribute.
A5 preserve exact group opening/closing bytes where existing writer retains them, foreign attributes/declarations, opaque and foreign child subtrees, comments/CDATA/PI/text as existing passthrough, unknown child order relative to existing schema slots, dataSource/headerSource/odso raw producer bytes, unaffected settings/package members and relationship graph. Only generated roots gain needed declarations. No forced outer w prefix or declaration removal.
A6 both private mutation pipelines, every schema insertion position and removal-only branch, empty modeled fragment no redundant declaration, parent correct binding output unchanged, nested generated Word elements inherit exact root closure. Later sibling must not inherit namespace scope from a preceding self-closing group, preserving existing scope-isolation control.
A7 current public Native document variable, compatibility getter/update/remove/save paths and mailMerge package snapshot, relationship-owned alternate settings path, Python same-input settings/mailmerge binding rider. CLI/WASM do not gain surfaces. Actual before/after/current/reopened values and namespace resolver scans are independent assertions, not prefix-string matching. Existing private mutation closures execute once, refusal leaves Native document/package/live handles unchanged.
A8 no-op saves are exact retained-source byte comparisons, canonical good-input output stays identical,49hash baseline unchanged expected, no rerecord. Any actual sample delta must be isolated/declared/reviewed, not automatically promoted. No rendering/native Word execution promise.

## Test plan

Prototype pending source lease AND actual providerF340 completion for implementation readiness. An interim design scratch prototype may compose approved provider candidate only with exact historical boundary and no done claim, after authorization. Authenticate explicit cwd/manifests/complete inputs/config and unique target per tree. Base tests compile and fail qualified namespace/reopen assertions for docVars/mailMerge/compat while correctly bound controls pass. Fixed same tests pass. Add lower tests in existing settings.rs module and Native asserting regression in existing regression_test.rs or existing integration_test.rs, no new test binary/file.

Concrete discriminating mutants: parent-root scope instead of group scope, skip qualification in list writer, skip qualification in single-child writer, treat any prefix named w as Word regardless URI, qualify elements but not w attrs via wrong prefix strategy, qualify only first generated sibling, hoist Word declaration onto group overwriting foreign w, emit redundant declaration under correct parent, namespace scope leak from self-closing sibling, drop unknown child/alter insertion order. Each must compile and fail a named semantic/preservation assertion. If an impossible generated fragment mutation cannot reach an actual caller, do not count it as a kill. Source/target restored sequentially with receipts. A mutation comparing namespace by URI identity is necessary, simple output prefix assertions are insufficient.

Local earned checks: focused group namespace table, current historicalFV1/FV2/FW2 repro assertions on actual provider composition, full CompatibilityOption loop, existing settings preservation/scope/sequence controls and relevant Native staged setters/mailmerge checks. Scoped fmt/clippy/prose/adapters after implementation. Reserve unaffected whole lower/Native/export binaries, workspace suites, Python/WASM/package/native/49hash final risk union for integrated acceptance. No private draft productGREEN or final verification asserted.

## HLD impact

Update docs/hld/10-bindings-spec.md:1693-1706 settings paragraph: generated group children/attributes use actual qualified Word namespace under local group rebinding, retained group prefix/foreign members remain, getters survive save/reopen. Update mail-merge package paragraph:2882-2901 with the same shared lower guarantee and existing atomic graph preservation. HLD04 namespace preservation/staged publication already specifies intent, no change required. HLD14F347 acceptance remains, provider metadata belongs INT.

## Risk routing

Parser/serializer: HLD04 preservation/qualified ownership and HLD06 sequence rules, exact opaque bytes plus qualified element AND attribute assertions, aliases/default/rebindings and malformed/refusal controls. Shared semantic consumers: lower settings and Native/Python getters/setters/save/reopen, both actual group writer branches and approvedF340 composition. Public behavior: silent-loss repair with no new signature, final SemVer union. Grammar/collection: zero/one/many, duplicate/malformed/repeated groups and empty/removal no-op. No new API/module/trait/generic/dependency/flag, no layout/fonts/unit or performance claim. ExternalWord/schema validator/native oracle remains pending integrated work, no inferred application acceptance from XML reopen.

## Implementation checklist

- [ ] Re-pin providerF340 actualdone before claim, authenticate current shared lower settings source and own exclusive targets.
- [ ] Actual compiled BaseRED/fixedGREEN for variables/mailmerge/compat and both splice paths, good-bound controls unchanged.
- [ ] Add one semantic fragment-qualification helper in existing settings.rs, actual group scope only, no outer canonical prefix rewrite.
- [ ] Qualified element/attr, source/foreign unknown order/no-op preservation, callback/staged-getter/save/reopen and removal controls.
- [ ] Meaningful compiled mutants and exact restore, no duplicate baseline repins.
- [ ] HLD10 bounded edits, earned scoped checks, independent contract/code microscope until0D0S0N, integrated final riders retained.

## Contract closure

Source inventory identifies exactly two generated group-splice helpers and all consumers. Q59 is already registered, historical observations retained and not reclassified as current execution. No code prototype, new BaseRED/fixedGREEN, mutant or gate ran here. Approved F340 contract is distinct from provider actualdone, so claim remains blocked on its implementation. No truly new outside finding asserted.

## Open questions

Q1 choose generated-child-local Word declaration only when actualgroup w mapping is absent/foreign, preserving retained aliases/defaults/foreign declarations. Q2 retain existing root conflicting-w refusal and modeled-child canonical replacement policy, do not force rewrite outer prefixes. Q3 preserve raw unknown members and exact no-op source, qualify generated members only. Q4 implementation waits actualF340done and current-source composition, no adoption of rejected or historical candidates as shipping providers. These are concrete recommendations for INT, no selfapproval.
