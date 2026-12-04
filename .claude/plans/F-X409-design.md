# F-X409, Preserve imported row and cell cnfStyle payload during typed writes

**Status**: approved
**Sprint**: S96.1
**Size**: M
**Depends on**: none
**Test gate**: regression

## Problem

The actual qualified installed append diagnostic loses twelve named attributes from each of sixteen Taylor row cnfStyle elements. No-edit saves have zero structural differences. The frozen release Empty row reader stores only val at crates/rdocx-oxml/src/table.rs:2307 and the row writer emits only val at table.rs:2475. Cell leaf reading/writing has the same omission at table.rs:3107 and table.rs:3201. Source and actual evidence are pinned in the preceding A12-CNFSTYLE-PRESERVATION-FRONTIER-RESEARCH1 packet. All192 actual named attributes agree with the current API val ordering, but they are unmodeled payload and their loss is not waived as normalization.

## Spec reference

- docs/hld/07-inheritance-and-resolution.md, Word defaults and source ownership, lines15 to24: changed owners merge modeled values while retaining foreign attributes, quote/entity spellings, opaque children and schema order.
- docs/hld/04-opc-and-packaging.md, Producer read and writer authority: genuine current writer, original namespace and source custody, no inferred Source authority.
- docs/hld/10-bindings-spec.md:1841, existing TableConditionalFormatting and Paragraph conditional-region shape.
- docs/hld/12-testing-strategy.md:2564, The hash harness, all49 existing entries unchanged.
- .claude/WORKFLOW.md:406, mandatory unchanged output-stability gate.

Registered as Q-S961-INT-2390 in S96.1 on 2026-12-04. INT adopts val-only setter ownership with full unmodeled source retention under the standing user ruling. Independent contract closure remains required before approval.

## Approach

Keep cnf_style: Option<String> and every existing public signature unchanged. Retain complete qualified source cnfStyle occurrences in the existing ordered extra_xml fields of CT_TrPr and CT_TcPr. At the original read site, use the existing capture and namespace-closure path for the original event. Store opaque attributes, namespace bindings, children, comments, PI, whitespace and lexical ordering without reinterpreting named region flags. Keep the exact existing typed projection: Empty rows project val, expanded rows currently remain raw, and Empty/expanded cells project val. Do not promote an expanded row into a new typed semantic reader.

Replace the cnfStyle portion of each existing writer with one occurrence-aware merge at its existing schema boundary0. Preserve original raw bytes when its modeled val is unchanged. If current typed val differs, replace only the selected modeled Word val span using the current writer's escaping and namespace policy. Keep all other qualified attributes, children and lexical material exact. Do not write both a raw carrier and an extra generated duplicate. Sibling extra_xml entries retain their physical input order. A fresh typed value with no corresponding source occurrence uses the existing generated scalar writer.

The selected typed occurrence is the last occurrence that the existing reader actually assigned. Earlier accepted duplicates stay raw and in order. A genuine lower typed clear removes modeled val from every occurrence whose earlier assignment could revive the cleared value on reopen, without deleting its unmodeled attributes or children. Raw-only expanded-row occurrences stay raw and do not gain typed status. Named-only inputs remain preserved with typed None. No new grammar validity or application support is inferred from retention of an imported unsupported child.

Explicit setters continue to own only the existing val projection. They do not gain a named-attribute decoder or a precedence rule. A setter changes val and preserves every unmodeled named flag even if it then conflicts with the new val. This is the explicit proposed ownership policy for Root adoption. Native getters and layout still consume val. Clearing is not a request to erase opaque producer fields. A broader promise that named flags and val must be reconciled semantically would require a separate primary-schema/native compatibility decision and is not part of this preservation repair.

New retained row bytes must not become uncharged cache storage. Existing crates/rdocx-layout/src/engine.rs:8703 row_properties_bytes omits CT_TrPr.extra_xml, whereas cell_properties_bytes already counts its equivalent at engine.rs:8723. Add the existing raw_entries_bytes capacity/payload calculation for row property extra_xml within table_key_retained_bytes. It must count the tuple Vec allocation and each actual payload capacity through engine.rs:8640. Do not increase a cache budget, quota, Source allowance or resource limit. Writer raw copies and merge buffers use their existing actual writer/output accounting. Record added retention and merge work as real work, never a constant estimate or credit.

## Exact source footprint

Production edits are limited to existing crates/rdocx-oxml/src/table.rs for row/cell source retention and scalar merge, and crates/rdocx-layout/src/engine.rs for actual row retained-key storage accounting. Existing lower table.rs tests, existing layout engine.rs tests, crates/rdocx/tests/integration_test.rs and crates/rdocx-py/tests/test_core.py contain the regressions. The approved HLD impact below is included in the later source lease. No new crate, module, file, public type, struct field, trait, feature flag, wrapper or binding method is proposed. If actual implementation needs a further product file or changes one of these ownership decisions, stop and obtain Root's revised contract before editing it.

## Consumer map

| Rule | Entry points and outputs | Shared provider and caller policy | Lifecycle compared |
|---|---|---|---|
| Row retention | CT_TrPr original Empty/Start reader and existing to_xml/write_xml_role_in/write_xml_role_observed | Word expanded names, original source bindings, exact old val assignment domain | Read, clone, unrelated edit, publication, reopen |
| Cell retention | CT_TcPr leaf parser called for Empty/Start, existing writer variants | Same val ownership, original raw child payload retained | Read, nested table, typed assignment/clear, save/reopen |
| Existing Native API | Row/Cell set_conditional_formatting(TableConditionalFormatting) -> (), corresponding conditional_formatting() -> Option<TableConditionalFormatting> | Existing twelve-bit val only, no named-flag decoder | Held/fresh val, changed val, reopen |
| Dirty public append | Native Document::add_paragraph(&mut self, text: &str) -> Paragraph and Python Document.add_paragraph(text: str = "", style: str or None = None) -> Paragraph | Existing Python append_paragraph_candidate, binding document.rs:17840, Native document.rs:45071 | Public call, returned paragraph, held table owner, save/reopen |
| Source and observed writers | Existing Publication/Source variants and Styles reader/writer observers | Same owner/slot, original Result and actual output geometry, no new Source capability | Ordinary/observed output, fallback and failed prefix |
| Layout/cache | table_key_retained_bytes, row_properties_bytes, cell_conditional_selectors | Existing val-driven regions and actual retained-capacity budget | Retained bytes, cold/warm table result, same val rendering |

## Behavior contracts and evidence

| Surface | Exact contract | Evidence and discriminator |
|---|---|---|
| Existing val | Store and emit the same current String, getter retains existing twelve-digit validation | crates/rdocx/src/table.rs:271 and294, lower unit and Native setter controls |
| Attributes/payload | Every non-owned qualified attribute and raw child stays exact, including named flags, foreign names, escapes and namespace bindings | Complete original-source subtree and untouched-sibling comparisons, not tag presence |
| Placement | cnfStyle stays its existing first property boundary, imported duplicates retain occurrence order, no raw-plus-generated duplicate | table.rs:2463 and3487, mixed sibling fixtures |
| Unsupported source | Preserve accepted named-only, conflicting and opaque forms, do not silently decode/drop/normalize them | Named-only, conflicting, unknown, alias/default and expanded controls |
| Result/error | Existing parser, namespace, source/work errors retain their Result and original completed-prefix work, publication remains staged | Error-before-edit and unsafe destination controls, no retry or catch-and-succeed |
| Public API | No signature/default/None/unit/exception/collection-lifetime change, no new exposure | Existing stub _rdocx.pyi:1585, binding document.rs:17840, actual installed Python regression later |
| Numeric behavior | No new numeric conversion or bounds, Boolean fields still map to the existing val ordering | Multiple distinct enabled bits, exact val through mutation/reopen |
| Storage | Actual additional row raw Vec and payload capacity counts without larger budget | Existing engine helper capacity discriminator, spare-capacity fixture |

## Dependency readiness

No unfinished provider is made a formal dependency. The existing integrated val API and reader/writer are present. F-X298 is done in docs/sprints/BACKLOG.md:880. F-X358 and F-X387 remain in-progress and F-X394 remains pending at backlog lines940,987,994. Their work or proposals do not grant implementation readiness or Source authority here. This story repairs independently observed ordinary serialization. It does not reopen completed provider scope.

Before any later source phase Root must end or reconcile the original runtime/source guard freeze, authenticate the fresh integrated source and grant exactly one writer. Rebase against any changed lower/observer/cache provider source and obtain the actual affected-source review. Existing current/private Source and Styles observation contracts remain authoritative. Earlier F358/F387 bodies are reusable only by actual byte/contract applicability, not by this proposal. Candidate B shares the Native/Python integration files and proposed HLD file, so serialize those edits or grant separate exact leases. It is not a semantic dependency.

## Acceptance criteria

| ID | Input/setup | Expected observation/refusal | Consumer/test | Final gate |
|---|---|---|---|---|
| A1 | Producer-origin Empty row cnfStyle with val plus all named attrs, raw sibling before/after | After unrelated Native append, exact untouched full source cnfStyle and sibling/order preservation, no duplicate, same getter | cnf_style_row_payload_survives_dirty_append in existing integration entrypoint | regression |
| A2 | Empty and expanded cell cnfStyle containing raw attrs and child payload, direct/nested table | Full opaque payload survives, old typed val projection unchanged | cnf_style_cell_payload_and_children_survive_dirty_write in existing lower table module | regression |
| A3 | Named-only, agreeing/conflicting flags, foreign attributes, alias/default namespace and imported duplicates | Preserve all raw accepted data without new semantic interpretation, correct original schema slot | cnf_style_raw_forms_keep_qualified_occurrence_order | regression |
| A4 | Existing row/cell setters change val, repeated same-value setter, lower clear | Only owned val changes or clears, raw attrs/children retained, no stale prior val revival, fresh/held/reopen getters agree | cnf_style_val_assignment_merges_without_erasing_payload | regression |
| A5 | Source/Publication, ordinary/Styles observed paths, unchanged/no-context fallback | Correct original Result, original raw safety policy, actual observer owner/slot/emitted geometry, no invented Source grant | cnf_style_writer_modes_keep_real_payload_and_results | affected provider controls |
| A6 | Row raw carrier with spare tuple and payload capacity | table cache retained-key cost increases by actual storage, no budget increase or success after real limit failure | row_property_raw_storage_is_charged_by_actual_capacity in existing engine module | regression |
| A7 | Python public open/add_paragraph/save/reopen on source-injected synthetic package | Original cnfStyle full payload and public returned text/owner survive actual dirty publication | test_cnf_style_payload_survives_public_append in existing test_core.py | installed binding regression |
| A8 | Both unreduced authenticated public inputs and exact original append control | Original cnfStyle projection retained across three successive public calls, Taylor all16 nodes retained, original no-edit partner retained | Separate fresh Root diagnostic after integrated repair, no timing | actual full-input retention evidence pending |
| A9 | Existing val-only fixtures and whole baseline49 | Same val-only XML/getters/layout and all49 unchanged hashes, no rerecord | Existing lower/native/layout controls plus integrated harness | integrated /verify |

A8 covers this story's raw preservation frontier only. Other actual section-property, physical-index, note or public-row defects stay assigned/pending independently. Do not claim whole-body public semantic admission, all10 F394 rows or public latency from cnfStyle success. No exception erases an unrelated structural difference.

## Test matrix

| Case | Combined states | Wrong repair rejected |
|---|---|---|
| C1 | One typed Empty row, all12 named attributes, val-only no-edit partner, unrelated append | Raw no-edit reuse disguising dirty-write loss |
| C2 | Empty/expanded cells and nested table with raw children/comments/PI and escaped attributes | Attribute-only fix that discards payload or consumes children twice |
| C3 | Named-only and conflicting flags with Word alias/default namespace plus foreign lookalike | New named decoder, QName-only match or blanket normalization |
| C4 | Two accepted occurrences, raw siblings before/between/after, setter change and lower clear | Duplicate emission, wrong selected occurrence or stale value revival |
| C5 | Same source through actual ordinary/observed Source and Publication writer entry points | Unselected new Source authority or incorrect observer intervals |
| C6 | Allocated spare-capacity row raw vector and payload, existing cache threshold | Free new retention or larger budget |
| C7 | Original public installed append on both full inputs, unchanged targets/oracle | Reduced fixture substituted for original public failure |

## Rejected alternatives

- Drop equal named flags as redundant: violates actual raw preservation and cannot establish independent-consumer equivalence.
- Add public named-flag fields or infer precedence: unnecessary API/model expansion for this preservation repair.
- Reuse saved output as the new oracle: hides the actual first dirty-save loss.
- Retain raw and emit a second generated cnfStyle: changes cardinality, order and precedence.
- Reparse the entire document to recover attrs: original event is the actual producer and already owns these bytes.

## Test plan

| Timing | Category | Exact proposed test/gate | Required evidence |
|---|---|---|---|
| Before implementation | regression | Freeze producer-origin fixtures and old-source bodies for A1/A2/A7 | Actual semantic old-source RED, not compiler/setup failure |
| Local scoped | compiler | cargo check -p rdocx-oxml -p rdocx-layout -p rdocx --all-targets --all-features | Actual successful identified affected source build |
| Local scoped | regression | Existing test modules/selectors named A1 toA7 | Actual catalogue and whole bodies, repaired GREEN and same-input controls |
| Root installed | binding/public | A7 and A8 under a fresh source-bound ordinary release wheel/runtime | Exact wheel/source/interpreter/RECORD provenance, public API only, no timing |
| Final integrated | regression gate plus riders | /verify integrated union, scripts/hash_harness.py --check | All49 unchanged, shared-provider/raw preservation and normal sprint gates |

These are future proposed gates, not execution instructions or granted compiler/binary authority. Actual finite build/catalogue/body and installed protocols require separate reviewed Root grants. Native/Word parity beyond exact preserved source and unchanged existing val behavior is not claimed. No external oracle fetch or run was performed.

## HLD impact

- docs/hld/04-opc-and-packaging.md: describe the implemented bounded cnfStyle source-occurrence merge and val-only ownership, exact opaque payload retention and unchanged authority.

Root's story registration changes docs/hld/14-development-backlog.md before canonical design adoption. It is separate intake work. Existing docs/hld/10-bindings-spec.md API remains unchanged, and no binding/stub or inheritance/render algorithm update is proposed. The sole canonical plan must retain this exact HLD implementation list once adopted.

## Risk routing

Parser/serializer: read HLD04 and HLD06 preservation strategy, prove qualified raw subtree bytes and child order. Compatibility/ordering and shared semantic consumers: use the existing differential-testing composition discipline, source-origin RED/GREEN and same-input Native/binding/save/reopen/layout discrimination. No external parity claim without its own pinned primary oracle. Bounded cache storage change: actual capacity and threshold controls with unchanged limit, deterministic existing rendering baseline. No new public API or binding production diff, crate graph, numeric conversion, cache projection or feature flag. Installed binding regression is consumer evidence, not permission to alter PyO3 policy. Union riders run once at final integrated acceptance.

## Hash harness

Expected unchanged for all49 existing entries. Never rerecord to absorb preservation or resource changes. Any unexpected existing output delta stops adoption until separately explained and approved as its own behavior change. Existing producer fixtures do not replace the mandatory harness.

## Implementation checklist

- [ ] Root registers the exact size/dependencies/regression gate and one canonical plan, all questions resolved there.
- [ ] Fresh source/lease/provider readiness, original evidence and old fixtures frozen.
- [ ] Source-occurrence retention and val-only merge cover actual row/cell Empty/Start branches without API changes.
- [ ] Actual row cache retained storage accounted, no quota/Source allowance added.
- [ ] Whole old-source semantic RED and repaired GREEN, all existing affected controls retained.
- [ ] Native and actual installed Python append prove dirty write and reopening on synthetic and full inputs.
- [ ] HLD impact implemented, independent source microscope, scoped and integrated qualification complete.

## Open questions

| ID | Affected story | Decision and recommendation | Status and answer/source |
|---|---|---|---|
| Q-S961-INT-2390 | F-X409 A1 to A9 | Preserve opaque named attributes while existing setters own only val. Do not add a semantic flag decoder or normalize conflicting flags. | Answered. INT adopted the recommendation under the standing user direction on 2026-12-04. Independent contract pass1 is clean. |

## Contract closure

Root read the complete original draft at c3cc72 and the complete independent contract pass1 at93952a. The report has0 defects,0 smells,0 nitpicks and authenticates the selected row/cell occurrence and clear laws, actual callable signatures, Source/Styles namespace and output custody, actual row-capacity accounting and dirty-publication discriminators. No product scope changed after that assessment. Root approval selects this bounded contract only. New actual source/lease applicability, claim, implementation, independent source microscope and real scoped/final gates remain required. No worker is claimed by design approval.

## INT registration and current design disposition

The registered size, dependency and regression gate match HLD14, CURRENT_SPRINT and BACKLOG. The design is approved after independent contract assessment and Root closure. Implementation still requires fresh source and exclusive leases. Registration grants no implementation lease or acceptance. Original ignored preparation is historical source support, and this is the sole canonical design.
