# F-X347, Keep settings group children in the Word namespace

**Status**: completed
**Sprint**: S96.1
**Size**: S
**Depends on**: F-X340
**Test gate**: regression

Canonical revision3 design draft adopted by the INT after full423line candidate/HANDOVER read and complete source/evidence authentication. Normal prototype author `/root/contract_334` continues revision2 by `/root/contract_337`. INT explicitly granted this bounded private Source phase before design approval. Current actual proof below supersedes R2 pending-execution wording only. The canonical plan and earlier private evidence remain unchanged. This is draft, with independent nonauthor contract review and INT approval required. Neither author may perform that independent review. No formal claim, implementation completion or final qualification is supplied.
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

F340 is actual LOCALdone at source2ca7ce3b/checkpoint7090e485, while F347 remains pending with this draft. That resolves the old provider blocker, not design approval or formal implementation. The exact R3 snapshot and all current Source/config pins are recorded below in EXPORT.json and ORIGINAL-358.json. R2 SOURCE-PINS.json belongs to its immutable design-2 package, not this new producer.

Historical F340 Outside1 and retained FW2/FV2 outputs remain attributed to their original producer. R3 additionally executes the real current-provider Base/fixed consumers. A future formal claim must re-pin then-current committed F334/Q88/F331/F337/F340/F361/F364 and other integrated providers, preserving their actual code. No old whole prototype transplant or retired target reuse.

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
4. Preserve every generated byte except the needed top-level declaration additions. Reuse the existing event writer with unchanged raw BytesStart attribute payload, never decode/reconstruct value attributes. Top-level Empty and Start roots each get their own declaration, nested children inherit. Assert exact byte identity outside those insertions. The no-shadow Cow fast path avoids an extra fragment copy. A shadowed private already-closed fragment is inspected and can use a temporary buffer before returning the original borrowed slice, with no claimed allocation-count measurement.
5. Both consumers compute the qualified replacement once after the existing group-root scope calculation, before any use of that replacement. Add the same calculation to the actual Empty-root insertion branches. Use that one slice at all existing insertion points. Keep each removal-only branch, repeated-group policy, ordering, old child selection and unknown-event transport unchanged. No blanket changes to rewrite_ordered_child, OfficeMath or root prefixes.

The physical group start, alias/default spelling, foreign xmlns:w and producer attributes remain unchanged. A retained ns0:docVars with local foreign w keeps that binding while its generated w:docVar receives a local Word binding. Fresh groups and correctly bound groups gain no extra child declarations. Root-conflicting w still refuses through the old outer writer, after its old preceding group work. Do not move that refusal ahead of earlier raw/group parsing failures. Malformed or unproved raw fragments do not acquire a new accepted route.

A retained child can spell exactly the same `<w:docVar xmlns:w="..." .../>` as a generated child. XML syntax, bytes, a namespace declaration, successful parsing or equality to generated output does not prove origin. The helper is never invoked on captured producer children, arbitrary source_xml, dataSource/headerSource/odso payloads or raw fragments. Its proof is the call graph from the exact typed writers listed below, plus the actual current public and lower callers in revision3. Modeled children intentionally replaced by those setters keep their existing canonical replacement behavior, while unselected producer bytes retain their existing preservation boundary.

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
| Generated closure | Actual retained group local scope against checked final-root binding, every top-level generated Word child, both element/attributes | Actual current Base namespace/getter RED, fixed and restored GREEN, historical fixtures remain attributed |
| Source preservation | Retain group prefix, foreign mapping and opaque children, do not rewrite root scope | Both actual helpers and group forms, complete retained twins/raw bytes, no-op and no-w controls pass |
| Read/edit/reopen | Existing Native variables/compat/mailmerge values agree after reopen | Actual16 Native contexts, same getters/snapshot and reopened values, normal/alternate settings owners |
| Refusal/no-op | Existing root-conflict and malformed refusal, empty removal and no-op behavior | Actual unchanged root/entity error order, empty/removal/missing controls and staged rollback, no new root support/API |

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

The INT granted revision3 representative proof on the exact snapshot below. Actual prototype Base/fixed observations now exist and independent nonauthor review remains required before approval. A future formal claim must re-pin current committed providers, use its own fresh target and earn actual claim-Base RED/GREEN. No historical prototype replaces that work.

Tests are in the existing settings.rs module and integration_test.rs. INT separately adopted ONE cfg(test) function in the existing Native document.rs test module for actual once-only staging and rollback. That file has test-only changes, with unchanged production. No new shipping file/module/test binary.

Concrete discriminating mutants: parent-root scope instead of group scope, skip qualification in list writer, skip qualification in single-child writer, treat any prefix named w as Word regardless URI, qualify elements but not w attrs via wrong prefix strategy, qualify only first generated sibling, hoist Word declaration onto group overwriting foreign w, emit redundant declaration under correct parent, namespace scope leak from self-closing sibling, drop unknown child/alter insertion order. Each must compile and fail a named semantic/preservation assertion. If an impossible generated fragment mutation cannot reach an actual caller, do not count it as a kill. Source/target restored sequentially with receipts. A mutation comparing namespace by URI identity is necessary, simple output prefix assertions are insufficient.

Local earned checks: focused group namespace table, current historicalFV1/FV2/FW2 repro assertions on actual provider composition, full CompatibilityOption loop, existing settings preservation/scope/sequence controls and relevant Native staged setters/mailmerge checks. Scoped fmt/clippy/prose/adapters after implementation. Reserve unaffected whole lower/Native/export binaries, workspace suites, Python/WASM/package/native/49hash final risk union for integrated acceptance. No private draft productGREEN or final verification asserted.

## HLD impact

Update docs/hld/10-bindings-spec.md:1699-1710 settings paragraph: generated group children/attributes use actual qualified Word namespace under local group rebinding, retained group prefix/foreign members remain, getters survive save/reopen. Update mail-merge package paragraph:2886-2903 with the same shared lower guarantee and existing atomic graph preservation. HLD04 namespace preservation/staged publication already specifies intent, no change required. HLD14F347 acceptance remains, provider metadata belongs INT.

## Risk routing

Parser/serializer: HLD04 preservation/qualified ownership and HLD06 sequence rules, exact opaque bytes plus qualified element AND attribute assertions, aliases/default/rebindings and malformed/refusal controls. Shared semantic consumers: lower settings and Native/Python getters/setters/save/reopen, both actual group writer branches and approvedF340 composition. Public behavior: silent-loss repair with no new signature, final SemVer union. Grammar/collection: zero/one/many, duplicate/malformed/repeated groups and empty/removal no-op. No new API/module/trait/generic/dependency/flag, no layout/fonts/unit or performance claim. ExternalWord/schema validator/native oracle remains pending integrated work, no inferred application acceptance from XML reopen.

## Implementation checklist

- [x] Actual F340 LOCAL checkpoint and new current-provider prototype export, own exclusive target, complete358 guards.
- [x] Genuine compiled original-producer RED and fixed/restored GREEN for all fresh families, both splice writers and both group forms, with no-w controls.
- [x] Minimal private helper and four caller placements, original owner selection and final-root guarantee preserved, shipping settings.rs only.
- [x] Qualified elements/attributes, all65 compatibility options,13 mailMerge members, retained twins/raw references, no-op/removal/error and actual Native staging proofs.
- [x] Ten meaningful compiled semantic mutants, exact restoration and real post-restore rebuilds. Failed setups retain no semantic credit.
- [x] Current strict affected all-target/all-feature checks, formatting, prose,26 adapters and real diff check, no baseline write.
- [x] Independent nonauthor design contract review and INT approval.
- [x] Fresh formal claim/start on actual committed providers, actual formal RED/GREEN and scoped evidence, HLD10 intent and clean independent code microscope.
- [ ] Reviewed integration and all named final acceptance/delivery riders.

## Contract closure

All eight original A-ID promises above remain intact. Actual producer origin is the concrete typed caller graph, not byte/declaration similarity. No public API or Source policy is added. Two existing splice writers retain original owner selection, and their checked final-root guarantee bounds the new closure. The complete actual proof and earlier failed attempts are separately identified below. This draft does not self-approve, supply a formal claim or complete a provider.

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

## R2 finite discriminating proof recipe, retained contract

Use existing settings.rs tests for a table over docVars, compatSetting, compatibility-toggle and mailMerge list/member paths. For each family run zero/one/three generated children where admitted, Start-End and Empty group forms, root w/alias/default and group Word alias/default forms. Destination modes are local foreign w, local Word w, no local w under a root already binding w, and no local w under an original alias/default root lacking w. A namespace resolver must inspect expanded element AND attribute names after mutation. A literal prefix count alone is insufficient. The no-w alias/default cases must assert the outer writer's one root declaration and zero new child declarations. Local URI character references resolving exactly to Word are positive no-insertion controls.

Retain historical FV1 Kept/ProbeVar and FV2/FW2 fixtures verbatim. Assert getters, qualified saved XML, reopened values, schema sequence and relationship ownership in the actual current F340 composition. For 13 mailMerge members and every CompatibilityOption variant use asserting loops over the actual finite enum/member inventory, recording outcomes rather than inventing a coverage count. Test removal/absent replacements, later repeated groups receiving empty replacement and missing-group creation. Preserve the existing repeated/duplicate/malformed policy, including refusal where it already applies.

Producer-preservation twins must include an opaque retained Word child and foreign child with byte-identical declaration spelling to a fresh generated root. Inspect lexical bytes and physical parent position: neither raw twin may be routed through the helper. Include opaque unknown attributes with single/double quotes, ampersand/entity spellings, whitespace, comments, PI and CDATA under the existing passthrough policy. Explicitly test root-conflicting w plus a preceding earlier malformed group error to preserve old first-error order, and a standalone root-conflict refusal. Do not promise broad validation of inputs that current ingress admits as opaque.

Keep the original ten named mutant intents. Strengthen the redundant-declaration mutant with the original alias/default-no-w case. A mutant using original root scope without the group's local shadow must fail expanded-name assertions, while one treating any missing original w as requiring a child declaration must fail exact output. Add no extra count claims: each variant earns semantic credit only after actual compile, identified binary and named assertion failure. A private generated-conflict guard is a fault control rather than an unreachable shipping mutation kill.

Those proof obligations were pending in the R2 read-only phase. The actual R3 proof below discharges bounded prototype correctness and scoped checks, with independent contract review still pending. R2 itself ran no prototype or application. Final suites, Python/WASM, 49-entry hash check, source union, Word/hosted CI/three-host SemVer and other applicable sprint riders remain the integrated gate. Never rerecord a baseline.

## INT revision2 mechanism adoption

Before R3, the INT adopted the group-local shadowing mechanism for prototype consideration after reading R2. Both actual parent chains guarantee final root w=Word or their old late error. Missing original w alone requires no child declaration, and retained origin is never inferred from bytes. That disposition approved neither a plan nor a fixed result. The original full R2 disposition remains in its unchanged canonical/private package. R3 actual outcomes below now replace only its earlier pending-execution state. Independent contract review and INT design approval remain required.

## Revision3 actual provider snapshot and provenance

One new physical tree `/private/tmp/s961-f347-design-3/tree` and its exclusive
`/private/tmp/s961-f347-design-3/target` are used sequentially. CanonicalHEAD is
733c35ef531c317b45e7db415faf55286155a808 plus the actual staged reviewed F342
providers. This is explicitly a working-source provider composition, not a
committed claim Base. All5007 tracked source files match canonical before and
after export. No .git, untracked360 review, target or held worktree is copied.
ORIGINAL-358.json hashes to55628966b93bf93cf622aa8cb25ba85bf9b15f00a2d64b1b41895d2a77e67526.
Original Field88669238, Templatef8c1710f, NativeDocd7bb10a0 and lower77b779b1/
66decbf9 preserve current F334/Q88/F331/F337/F340/F361/F364 and18 F320 pins.
Later canonical F360 integration does not retroactively change this snapshot.
Original integration source is archived from the matching733c35ef Git object.

All Cargo runs use pinned Rust1.97.1, locked/offline/jobs2, stack8388608 and
consistent DEV/TESTopt1 semantic profiles. Absolute UVPython3.12.13 orchestrates
and generic Python is pinned ahead of system paths. Exact features and profile
are in actual artifact receipts. No NativeAll, Word, rendering or performance
qualification is inferred.

## Existing public contract, defaults and unchanged policy

No new public signature or default. Actual Native calls remain:

| Existing callable | Exact boundary |
|---|---|
| document_variable(name: &str) -> Option<&str> | Borrowed value, missing None, no new collection getter |
| set_document_variable(name: &str, value: &str) -> Result<()> | Existing key replacement, empty string distinct from removal |
| remove_document_variable(name: &str) -> Result<Option<String>> | Missing None, unchanged no-op policy |
| compatibility_settings() -> &[CompatibilitySetting] | Existing ordered model values |
| set_compatibility_setting(name: &str, uri: &str, value: &str) -> Result<()> | Existing compound key and selective removal policy |
| remove_compatibility_setting(name: &str, uri: &str) -> Result<Option<CompatibilitySetting>> | Existing absence/ambiguity policy |
| compatibility_option(option: CompatibilityOption) -> Option<bool> | Absence distinct from false |
| set_compatibility_option(option: CompatibilityOption, enabled: bool) -> Result<()> | Existing true/false encoding and schema slot |
| remove_compatibility_option(option: CompatibilityOption) -> Result<Option<bool>> | Missing None, no namespace addition for empty replacement |
| mail_merge_settings() -> Option<&MailMerge> and set_mail_merge_settings(value: MailMerge) -> Result<()> | Same13 optional members and existing narrow semantics |
| remove_mail_merge_settings() -> Result<Option<MailMerge>> | Existing retained-opaque-group policy |
| mail_merge_package(&self) -> Result<Option<MailMergePackageOptions>> | Actual immutable graph/snapshot getter, not an invented snapshot type |
| set_mail_merge_package(options: MailMergePackageOptions) -> Result<()> | Existing graph/source validation and staged commit |
| remove_mail_merge_package() -> Result<bool> | Actual Boolean result, not Option |

No numeric conversion, rounding, unit, accepted owner, parameter omission or
handle-lifetime policy changes. Existing MailMerge Option fields keep their
prior defaults and bounds. Lower error partial-model behavior remains its old
policy. Native staging owns atomic publication. No public callback is added.
Python same-input binding qualification remains final. No CLI/WASM entrypoint
is added, and final compatibility union remains authoritative.

## Actual A-ID evidence map and local discriminator names

| A-ID | Actual bounded evidence | Remaining boundary |
|---|---|---|
| A1 | Lower matrix variables, Kept/ProbeVar/empty escaped UTF8 values, repeated lists/removal, Native variable getter/update/reopen at both owners | Formal current-claim and final binding/Word |
| A2 | All13 actual lower modeled members and order, Native package full settings/snapshot/reopen and relationships | Formal claim and final schema/Word |
| A3 | All65 CompatibilityOption variants with both Boolean values, remove/missing controls, compatibility list and Native actual first group | Formal claim and final binding |
| A4 |64 rows across w/q/default root/group, local foreign/correct/missing w, charref root URI and local URI, both group forms | Final integrated Source/schema union |
| A5 | Complete retained twins/comments/CDATA/PI/group lexical bytes, raw dataSource/headerSource/odso, opaque part and relationship ownership | Final complete integrated preservation corpus |
| A6 | Both list/single splices and Empty/Start group branches, multiple fresh children, no-w child-declaration0 controls, original self-closing sibling scope | Fresh formal Source re-pin |
| A7 |16 Native contexts normal/alternate owner, actual once-only stage success and mutation-then-Err complete byte/model rollback | Installed Python and final current-provider union |
| A8 | Exact retained no-op bytes, borrowed no-shadow fragments, original canonical-module controls and expected unchanged49 | Actual final hash49 and native qualification |

Five lower tests are fx347_generated_settings_groups_preserve_values_and_actual_namespaces,
fx347_every_compatibility_option_roundtrips_and_removes,
fx347_original_owner_scope_empty_groups_and_error_order_stay_distinct,
fx347_repeated_lists_and_raw_merge_members_keep_their_original_scope and
fx347_fresh_closure_borrows_without_shadow_and_bounds_insertions.
The last is a post-introduction private helper guard, absent from original
producer builds rather than falsely labelled compile RED. Its Start fragment
and impossible conflicting namespace are private transport/fault controls,
not admitted public arbitrary-XML inputs or shipping-caller mutation kills.

Native integration functions are
fx347_public_settings_and_merge_keep_values_at_actual_relationship_owner and
fx347_relationship_shadow_keeps_closed_source_leaves_and_foreign_payload.
The actual Native test-module function is
fx347_settings_staging_invokes_once_and_rolls_back_after_prior_change.
The five real upstream Source tests exercise foreign producing rejection,
generated roles/sticky failure, current writer-source/copy ledger, related
picture source and recursive selected-note/glossary source. No fake payment,
new Source authority or disabled meter is introduced.

## Actual original and fixed outcomes

Final original lower producer prefix is byte-identical to the export before
new tests. Its corrected four Base assertions run with build0 and1PASS3FAIL,
all64 rows and130 option observations reached. The helper-only fifth test is
not present. The fixed and post-restoration lower five tests pass. An affected
settings-module immutable replay gives original33PASS3FAIL and current37PASS,
no ignores. All32 existing settings tests are preserved and pass.

The actual unchanged Native producer completes all16 final contexts with its
successful build before assertion101. All four family mutations lose reopened
values/qualification under a true first-owner wshadow, at normal and alternate
settings paths. The mailmerge package can reparse output before returning, so
its live getter also fails. Correct no-w cases pass. Fixed and restored actual
builds pass all16 and both Native tests. The Native once-only/rollback test and
all five actual Source controls pass on both sources.

Relationship-prefix challenge is inherited F340 behavior, not another F347
repair. The original graph with locally closed r:id leaves is actually admitted
before mutation under group r=urn:foreign-r. The actual package setter and
reopen succeed, all4 relationship IDs resolve the actual relationship URI,
retained headerSource bytes remain exact and an opaque r:flag stays foreign.
field.rs placed_merge_element at24166 closes fresh used bindings. headerSource
at23881 is Keep, with no fresh headerSource authoring route. No new r defect,
intake or extra F347 namespace policy is inferred.

## Failed attempts and observer/lint transport

Initial raw-string formatting error has no semantic credit. First Native build
fails on a test-only bool/Option misuse. The next Native build fails only on
the new staging test assuming a nonexistent Native collection getter, corrected
to the actual private settings model accessor. Both compile failures remain
separate. Later11-row public execution stops at an actual live mailmerge getter
failure, then the carrier accumulates it and completes16. A default first compat
group initially made later appended-shadow compat a valid repeated-group
positive. The final fixture shadows the real first owner. Earlier evidence is
not relabelled as the decisive Native shadow test.

The first fixed lower outcome is4PASS1FAIL solely because its observer compared
raw namespace URI spelling in ctx7. Pinned quick-xml0.41 name.rs:339-357 explicitly
states Namespace is non-normalized and entity references remain unexpanded.
Only the independent test observer is corrected to expand URI references.
The exact original lower producer is rebuilt/re-executed with the corrected
assertions before restoring fixed GREEN. Root URI character-reference coverage
is also explicit. Production namespace policy is unchanged by observer work.

Ten mutation attempts are real semantic kills after successful builds. An
initial variant-construction lookup failure occurs before mutation. M7 first
fails compilation on unsupported FromUtf8Error conversion, with no kill credit.
The corrected M7 really compiles and fails the retained foreign group-start
assertion. A continuation then reads the wrong older receipt after that actual
completion. Metadata is corrected against the real new source/exe/log/receipt,
without rerunning a completed criterion or crediting the compile failure.

First scoped check0 and strict Clippy101 are preserved. The sole lint is an
unused mut in the new rshadow integration getter. Only that one token changes,
all357 other inputs and every shipping/lower assertion byte remain exact.
TEST-LINT-APPLICABILITY.json retains old/new full manifests and precise ten
lower-mutant applicability. No old full358 execution is relabelled. Actual
postlint rebuilt current GREEN and all current scoped checks follow.

## Ten actual meaningful compiled mutants and restoration

| ID | Real shipping fault | Actual named failure domain |
|---|---|---|
| M1 | Final-root scope substituted for local group shadow | Real namespace/getter/options/raw caller assertions |
| M2 | List writer skips fresh closure | Variables and compatibility lists |
| M3 | Individual writer skips closure | Compatibility options and mailMerge |
| M4 | Prefix name w treated as Word regardless URI | Actual foreign-w child/attribute/getter failures |
| M5 | Element gets a separate Word prefix while w attrs stay foreign | Actual typed getter/attribute contract |
| M6 | Only first generated sibling closed | Real multiple-variable/compatSetting caller |
| M7 | Group foreign-w binding overwritten instead of closing children | Exact retained group start3/false/variables |
| M8 | Always close even where final parent already supplies w | Canonical and original alias/default no-w declaration controls |
| M9 | Empty sibling scope leaks into later owner selection | Actual original-owner scope isolation |
| M10 | Unknown retained child dropped by single-child writer | Real retained twins/raw-member preservation |

Each of10 compiles0, executes actual shipping caller assertions and exits101.
No mutation is credited solely from a private helper fault control. Some tests
abort at their decisive preservation assertion, so no all64-mutant completion
is invented. M1-M6, M7 and M8-M10 have separate authenticated continuation roots.
Every variant restores its exact358 Gold. After the one test-only lint token,
shipping/lower-source applicability remains exact and current full358 rebuilds
are separate. MUTANTS-VERIFIED.json records actual source, executed artifact,
profile, failure and restoration provenance.

## Finite work and actual Source boundary

No-shadow and empty replacement return the original Cow slice. Only a genuine
group-local shadow inspects generated fragment events and owns one output
buffer, initially allocated to the known original fragment length. No unchecked
new length sum is used for that allocation. Added top-root start-tag lengths
and total projected output growth use checked subtraction/addition. Typed2
and private Start/Empty tests prove exact added declaration bytes, unchanged
other bytes and nested inheritance. Existing Vec allocation conventions remain,
with no OOM measurement or fabricated quota payment. No runtime overflow/OOM
claim is made from finite fixtures. Actual code and tests establish the finite
one-pass mechanism and bounded output growth, not RSS/timing acceptance.

Only actual caller-generated fragments enter this helper. It has no Work,
FieldXmlEmission, grant, Source identity or Original-role parameter. The actual
upstream Source tests pass without any new authority, budget or meter change.
No preserved source is normalized or routed through generated-fragment closure.
Native complete-byte/model rollback is distinct from lower setter error policy.

## Current scoped gates and future qualification

Current affected rdocx-oxml/rdocx all-target/all-feature check and strict Clippy,
workspace formatting, prose,26 adapters and whitespace check all exit0 after
postlint rebuilt GREEN. The export carries no .git. Adapter check uses the
unchanged existing explicit-root check/expected_files functions. Prose receives
all original gated tracked Markdown paths explicitly. A private baseline index
built from exact original three source files supplies a real git diff --check
with raw0, without canonical Git state or any repository commit. No CLI failure
is relabelled successful. Source/config358 guards match over each command.

A future formal implementation must re-pin actual committed current providers,
repeat genuine claim-Base RED/fixed GREEN, implement the exact HLD10 work list,
refresh earned scoped checks and obtain independent code microscope. The
bounded regression is the local correctness gate, not native application or
schema qualification. Any actual future provider-prefix exception requires its own explicitly approved
genuine LOCAL gate, real formal consumer, reviewed source ancestor, focused
interactions and passed status policies, with final debt retained. F350 is not
a declared F347 consumer. No prefix exception or completion is adopted here.

Full workspace/Source/resource/schema/risk, installed Python/bindings, CLI/WASM,
Word16.115/native/oracles, hash49, hosted CI, three-host SemVer, RSS/timing and
final verify/review/delivery remain pending. No sample generation, baseline
rewrite, formal claim/status/commit or canonical plan write occurs here.

## Rejected alternatives

- Hoist or rename the retained group: changes producer scope and opaque bytes.
- Close on missing original w: redundant children under the checked final root.
- Normalize all imported fragments: declaration spelling is no origin proof.
- Repair r or Source quotas here: actual inherited r control already passes,
  and this helper has no authority or payment surface.
- Rewrite whole Native/old prototype files: loses actual integrated providers.

## HLD10 proposed intent for formal implementation

Generated docVar/compatSetting/compatibility-toggle and bounded mailMerge child
roots bind Word locally only when their actual retained group shadows final w.
The group QName, producer declaration and opaque children stay untouched. A
successful outer settings writer supplies root w or preserves its old error.
Missing original w alone needs no child declaration. Existing Native getters
and relationship-owned settings publication retain corrected values through
save/reopen, with unchanged staged graph/error behavior. Raw relationships and
retained headerSource/odso/dataSource keep their actual namespace context.
HLD04 already specifies preserved namespace intent, no extra HLD file selected.

## Final phase boundary

Shipping source, tests and HLD intent are frozen. Product Source lease returned
to INT after actual current gates. Only private evidence/candidate/HANDOVER
metadata follows. Draft status remains. Actual independent nonauthor contract
review and INT approval are still HARD pending. Both R2 and R3 authors are
excluded from supplying that independent verdict. No Source/target hold is
needed after the final evidence handoff.

## INT revision3 adoption before independent contract review

The INT fully read all423private candidate lines and HANDOVERd853ca68, including
actual caller/origin/error/work proof, all8AIDs,10compiledshippingmutants and
failed setup/URI-observer/lint/receipt transport boundaries. All5414final files
and358source identities authenticate. Complete5416file durable custody manifest
`4dc69119eb64534a0eec0f18f38a7a287c6f89ae6e02821607fcc7dbece6f46f`
preserves the whole frozen private source/evidence before this adoption.

Adopt the bounded existing Settings helper and four caller placements for
independent contract consideration. Actual inherited F340relationship closure
passes its rshadow challenge, no new rpolicy or outside finding. Corrected
original Base namespace/getter assertions and fixed/restored outputs retain
their exact source/artifact attribution. The single test-only lint correction
changes no shipping/lower-mutant boundary, without relabelling historical full
manifests. Both normal authors remain excluded from independent review.

The speculative F350prefix example is removed because no such formal dependency
exists. Actual formal implementation still needs a fresh then-current committed
Base, tests-first semantic RED, fixed focused regression/Source/error/preservation
controls, HLD10 work list, strict scoped gates and independent implementation
microscope. Reviewed integration in batch retains approved plan and final
acceptance debt. No provider-prefix exception is approved by this draft.

Plan remains draft and feature pending. No API, namespace admission, Source
authority, work allowance, dependency or baseline change is approved. Actual
current342/360/364/365-adjacent source must be re-pinned instead of old whole
Native or Field substitution. All final workspace/Source/resource/schema/risk/
binding/Python/CLI/WASM/native/Word/hash49/CI/three-hostSemVer/RSS/timing/full
verification/review/delivery obligations remain.

## INT approval after independent contract pass1

The INT fully read the complete contract and independent nonauthor report
`571bb1a70b21adc27ba30a21ff5a2c9544f9ca0c1dff4c4175f75ce4555d52ee`,
which reports0defects0smells0nitpicks. Both design/prototype authors are excluded
from that review. Its actual authentication covers5414final records,5416durable
custody records and358source inputs. Independent immutable executable replays
preserve actual original lower1PASS3FAIL, public1PASS1FAIL/all16contexts, current
fixed lower5/public2/staging1/Source5GREEN and all10compiled semantic mutants.
Observer, lint, failed setup and receipt corrections retain their precise scope.

Approve the bounded generated-child closure contract and HLD10work list.
No public API, namespace admission, Source authority, allowance or dependency
change is introduced. All8AIDs and original caller/namespace/preservation/error/
atomicity/order/resource boundaries remain. This closes design only. Earlier
draft statements describe their historical checkpoints, superseded by this
approval. Fresh formal claim must inherit then-current committed providers,
use a new exclusive target, demonstrate actual claimed-Base semantic RED and
fixed GREEN, satisfy scoped gates and independent implementation microscope,
then integrate the reviewed source. F340is actual LOCALdone, not finalqualified.

No genuine LOCAL provider exception is adopted. Actual F350does not depend on
F347. Reviewed batch integration retains in-progress status until actual final
acceptance unless a later explicit valid provider gate is approved. All final
workspace/Source/resource/schema/risk/binding/Python/CLI/WASM/native/Word16.115/
hash49/CI/three-hostSemVer/RSS/timing/fullverification/review/delivery remain
pending. No ledger, baseline, push or tag action follows this approval.


## Formal implementation closure and final-acceptance preparation

Actual claimed Base287e143540b6dd79a2b48e00db222d4a1168db1c inherits completed340/
342/360/364providers and18F320expectations, not365source. Formal tests-only
783c3f2d and reviewed Source8084e377de1555d42528516b4731681a4f2b862d are actual
worker evidence, separate from earlier prototype/candidate readiness statements.
The plan remains approved. All8AIDs remain intact and final acceptance pending.

Original lower4compile0/run1PASS3FAIL reaches64case and130option observations.
Actual Base public2compile0/run1PASS1FAIL reaches all16contexts, with inherited
rshadow positive. Staging once/rollback and5Source controls pass. Fixed and
postcampaign rebuilt lower5/public2(all16)/staging1/Source5and settings37pass.
All10fresh compiled shipping mutants fail original-producer caller assertions,
with exact358restoration, not solely new helper fault guards. Both affected
crates' strict all-target/all-feature check/Clippy, fmt/prose/26adapters/diff pass
on exact final Gold and unchanged HLD10. No test or Cargo repeat is needed for
this metadata preparation.

Independent implementation microscope pass1cd83ac3bd9c4b398406bc7e3f601dbbc363966169bc6510161c12987ebe01bab
reports0defects0smells0nitpicks. It authenticates231evidence files and358compile
inputs, reads the complete actual four-file committed range and affected caller
graph, and independently replays BaseRED, restored lower/public/staging and
all10fresh shipping mutants. Native production remains unchanged with one cfgtest,
actual F360integration prefix stays exact before the append, settings is the only
shipping repair and HLD10is the sole approved intent change. No Source or HLD
intent edits follow that reviewed source head.

Source358cf7a6fa3and evidence231manifest21c36176bind the reviewed actual state.
The49entry baselinea15fbb00is unchanged. This preparation closes local metadata
only, not integration, status or delivery. No later365composition is credited.
The structured handoff uses sprint-final-acceptance and the actual8084source
ancestor, with only metadata descendants.

NOgenuineLOCALprovider exception and no F350dependency edge is approved. Reviewed
integration retains feature in-progress until actual final acceptance unless
INT separately approves a valid later provider gate. Keep all8AIDs and final
workspace/Source/resource/schema/risk/installedPython/bindings/CLI/WASM/
NativeAll/Word16.115/oracles/hash49/hostedCI/three-hostSemVer/RSS/timing/fullverify/
sprintreview/delivery pending. Shared status/runstate/ledgers belong to INT and
are untouched here. No baseline re-recording, push, tag or final claim.

## F-X347 actual reviewed integration, final acceptance pending

Reviewed Source8084e377/preparedc3df1313integrate at
8e2b2cf6c8bd179b249b9907ef3806012c77fe2f. Actual current365production and its
existing tests remain byte-exact after removing only the reviewed44line Native
settings cfgtest. Templatefe5af81cremains unchanged. Settingsfcf880b3and public
append are exact reviewed worker bytes. HLD10disjoint merge retains both actual
365original-callback intent and reviewed347settings/mailmerge intent. No semantic
conflict or new Source behavior was introduced by reconciliation.

Actual canonical build0and29focused positive functions pass, including public
all16/rshadow, staged once/rollback, complete365own21and5Source controls. All358
inputs remain exact across compilation and execution. Lower5/settings37and
strictfloor retain their exact unchanged lower/dependency scope, without an
unnecessary lower rebuild. The633second build compiled only the two required
Native/public binaries, with no suite/oracle/risk expansion. Elapsed time is
orchestration provenance, not performance qualification.

Claim287e1435inherited an offset-repair phrase in its commit body. That is a
historical bookkeeping error. The approved contract and actual Source always
cover generated settings-child namespace closure. No F343offset scope or
unrelated dependency is adopted and history is not rewritten.

Planapproved, featureinprogress and all8AIDs/final acceptance debt retained.
There is NOgenuineLOCALprovider exception and no F350edge. Actual workspace/
Source/resource/schema/risk/installedPython/bindings/CLI/WASM/NativeAll/Word16.115/
oracles/hash49/hostedCI/three-hostSemVer/RSS/timing/fullverify/sprintreview/delivery
remain pending. No completion ledger, baseline recording, push or tag follows.
Reviewedstatuspolicy is separately recorded after this metadata transaction.
