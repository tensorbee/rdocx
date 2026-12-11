# F-X409, Preserve imported row and cell cnfStyle payload during typed writes

**Status**: completed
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

Production edits are limited to existing crates/rdocx-oxml/src/table.rs for row/cell source retention and scalar merge, existing crates/rdocx-oxml/src/properties.rs and crates/rdocx-oxml/src/paragraph_properties.rs for the shared lexical cnfStyle provider, existing crates/rdocx-oxml/src/text.rs for the concrete private accounting and substantive namespace reuse selected below, and crates/rdocx-layout/src/engine.rs for actual row retained-key storage accounting. Existing lower table.rs tests, existing layout engine.rs tests, crates/rdocx/tests/integration_test.rs and crates/rdocx-py/tests/test_core.py contain the regressions. The approved HLD impact below is included in the later source lease. No new crate, module, file, public type, public struct field, trait, feature flag, wrapper or binding method is proposed. Exactly two private ledger fields are selected in the accounting amendment below. If actual implementation needs a further product file or changes one of these ownership decisions, stop and obtain Root's revised contract before editing it.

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

- [x] Root registered the exact size, dependencies and regression gate in the sole approved plan, with the adopted decisions resolved.
- [x] Actual isolated source lease, original evidence and source-origin RED fixtures are frozen.
- [x] Source-occurrence retention and val-only merge implement the selected row/cell Empty/Start ownership without API changes.
- [x] Actual retained row-vector and payload capacity enter the existing cache storage calculation, without a larger quota or Source allowance.
- [x] Local old-source semantic RED and the repaired23 Rust regression union are qualified, retaining the applicable F410/PPr controls.
- [x] Actual Native dirty append, setters and reopen controls pass on the source-bound synthetic fixtures.
- [x] Approved HLD04 intent and independent source microscope are qualified for the final source.
- [x] Actual scoped local formatting and Clippy qualification pass for the final source.
- [ ] A7 installed ordinary-wheel Python synthetic append, save and reopen pass on the integrated source.
- [ ] A8 both unreduced public inputs pass their original successive3 append and no-edit retention controls, including Taylor all16 cnfStyle nodes.
- [ ] Actual full-workload resource/layout and shared-consumer riders pass with unchanged limits and deterministic fonts where applicable.
- [ ] A9 all49 immutable hashes, final integrated /verify and sprint review pass without baseline rerecording.

## Open questions

| ID | Affected story | Decision and recommendation | Status and answer/source |
|---|---|---|---|
| Q-S961-INT-2390 | F-X409 A1 to A9 | Preserve opaque named attributes while existing setters own only val. Do not add a semantic flag decoder or normalize conflicting flags. | Answered. INT adopted the recommendation under the standing user direction on 2026-12-04. Independent contract pass1 is clean. |

## Contract closure

Root read the complete original draft at c3cc72 and the complete independent contract pass1 at93952a. The report has0 defects,0 smells,0 nitpicks and authenticates the selected row/cell occurrence and clear laws, actual callable signatures, Source/Styles namespace and output custody, actual row-capacity accounting and dirty-publication discriminators. No product scope changed after that assessment. Root approval selects this bounded contract only. New actual source/lease applicability, claim, implementation, independent source microscope and real scoped/final gates remain required. No worker is claimed by design approval.

## INT registration and current design disposition

The registered size, dependency and regression gate match HLD14, CURRENT_SPRINT and BACKLOG. The design is approved after independent contract assessment and Root closure. Implementation still requires fresh source and exclusive leases. Registration grants no implementation lease or acceptance. Original ignored preparation is historical source support, and this is the sole canonical design.


## Post-F410 shared-provider and assigning-carrier closure

This amendment retains A1 to A9, the val-only ownership decision, public signatures, opaque preservation, schema order, unchanged49 baselines and existing HLD impact. It selects the concrete post-F410 implementation below. Root adoption and independent affected contract assessment precede a source lease. No new public field, type, module, decoder, parser, feature or Source capability is added.

### Exact helper extraction and caller distinction

First move the complete integrated write_cnf_style_source implementation from paragraph_properties.rs into existing properties.rs as pub(crate), with only name qualification/import changes at the existing PPr production and unit-test calls. Preserve its exact body, error/evaluation order and actual bytes. This is a dedicated behavior-neutral commit. The two actual consumer families are PPr and Row/Cell. A later separate labeled F409 behavior commit adds table retention/merge, the needed shared-provider behavior and cache accounting. Never hide behavior in the move.

The F409 behavior commit gives the shared helper one private existing StylesLayerFamily owner argument. PPr supplies Paragraph, Row supplies Row, and Cell supplies Cell independently of whether an observer is active. This is an existing concrete property-owner enum, not a new type or observer activation. Only these three actual owners are supported. PPr retains its prior strict attribute validation, missing-val refusal, original Some/None behavior, namespaces, allocation checks and escaping. Its supported domain does not expand through the new table branches. Update its two production and existing private-test calls explicitly.

Row/Cell preserve accepted opaque values on the unchanged/raw path. Use the helper's existing first-event/header reader and actual namespace operands, not another Reader or a new semantic flag decoder. Attribute syntax and qualified-name validation remain real, but do not newly strict-decode unrelated opaque attribute values before unchanged replay. The existing get_word_val_attr/attribute_text tolerant owned projection and original reader Result timing remain unchanged. Accepted escaped/raw unknown values must survive. Namespace safety and original Source/Publication refusal still apply. Do not catch a real failure and report success.

For a table assigning carrier with an existing Word val, Some replaces only its owned value span and None removes only owned val attributes. With no owned val, None preserves the entire carrier unchanged and Some inserts only the escaped owned attribute at the actual header boundary while retaining every other header/suffix byte. This table-only branch resolves named-only -> Some without an extra generated duplicate. A default Word namespace does not qualify an unprefixed attribute. Reuse a genuinely bound nonempty Word prefix, preferably the actual qualified element prefix. If none exists, select a fresh nonconflicting local alias through existing namespace policy and add only its necessary Word declaration. Do not overwrite a used binding, normalize an existing declaration or infer expected meaning from the final emitted frame. Count the inserted name, quotes, escaped value and any declaration in checked final length before merged allocation/reservation, using the existing escaping/prepaid transport and actual output path. A context that cannot be preserved refuses at the existing writer boundary.

### Existing extra_xml DATA and compatibility

Use usize::MAX as the private assigning-occurrence position in existing public CT_TrPr/CT_TcPr.extra_xml tuples, with effective schema boundary0. The original reader marks Row Empty and Cell Empty/Start occurrences after the same original val assignment, including assignment to None. Expanded Row occurrences remain ordinary unmarked raw data and do not gain typed reader status. Capture only at the same actual consumed event using existing capture and namespace closure. The original assigned/nonassigned and Styles event/Result order stays intact.

The numeric mark is DATA, not evidence of ingress origin. A caller may construct valid marked DATA directly in the existing public vector. Such a carrier participates in the same duplicate/clear semantics as reader-produced DATA but obtains no original frame, Source membership, source identity or authority. Before using a marked carrier, the same helper event/header operation must validate exactly one complete qualified Word cnfStyle carrier under actual bindings and its legal owner form: Empty for Row, Empty or Start for Cell. Preserve expanded cell contents opaque through the existing raw path. Invalid/malformed/wrong-name/foreign-lookalike marked DATA returns the real writer InvalidValue or existing XML/namespace error, rather than silently generating success or treating the mark as proof. Use the helper's one existing Reader cursor for this table-only structural validation: after its first Empty require EOF, or after its first Start consume that same original element and require EOF. Do not decode opaque child values or create another Reader. Count this actual table-only validation traversal, and preserve existing PPr traversal/error behavior. No pre-validation clone, second parser or hidden zero-work claim is selected.

This is a material interpretation of a formerly unused numeric position in a public DATA vector, despite unchanged Rust signatures/layout. Previously caller-supplied usize::MAX was not a recognized write_extras_at boundary. It now denotes an assigning carrier and may emit or refuse. Explicitly document this reserved-position meaning and test valid caller-built Row/Cell marked DATA plus malformed/foreign cases. Unmarked entries retain their existing semantics, even if their bytes look like cnfStyle. Whole Clone/Default/PartialEq retain their existing field behavior. No separate source capsule or bank is introduced.

Iterate ordinary boundary0 entries and marked entries in their original vector order. The last marked occurrence is the selected assigning occurrence even when its original assignment was None. Some leaves earlier assigning occurrences raw, merges that last carrier and suppresses the corresponding generated scalar. None clears owned val from every marked occurrence that could revive a prior assignment, retaining all opaque flags/children and leaving already val-less carriers unchanged. This differs from PPr's actual reader domain and must not be implemented by borrowing its source-selection assumption. With no marked carrier, retain existing generated Some behavior. Raw-only expanded Row data stays raw and is not retroactively selected as a typed carrier. There is no second generated scalar for an actually selected assigning carrier.

Handle this mark only in the dedicated Row/Cell boundary0 branch. Do not change generic write_extras_at or reinterpret arbitrary raw positions across other owners. Every non-owned named flag remains exact even if it conflicts with the new val. No reconciliation or precedence decoder is added.

### Actual writer, cache and public consumer closure

Construct PropertyReplayContext from each existing Row/Cell writer's real role, source_context, emission and actual Word-override policy. Ordinary None supplies no synthetic original frame. Existing raw source/namespace checks and work failures remain authoritative. Writer observation frames must surround the actual selected carrier emission, not a suppressed generated event or an unrelated extra. Preserve actual family, slot0, source occurrence ordinal, expanded-cell consumed endpoint and actual completed output/failure prefix. Reader assignment to None is still an assignment event for Row/Cell. The existing Styles readers/writers use these same original parser and writer entry points, with no new observer API or permission.

Add raw_entries_bytes(&properties.extra_xml, properties.extra_xml.capacity()) to the existing row_properties_bytes saturating calculation. This charges actual tuple capacity and every payload capacity exactly as the existing cell helper does. Row-level extra_xml is a different owner and does not pay this property storage. Do not double-charge an inline Vec header already included by owner sizeof, omit spare capacity or increase a budget. Actual capture/merge buffers, copies and Source/Styles failure work remain charged at their reached lifetime.

Native Row/Cell set_conditional_formatting accepts a nonoptional TableConditionalFormatting and returns (). It sets Some. Their immutable getters expose Option after the existing twelve-bit validation. Lower cnf_style=None is the clear control. Do not invent a Native optional setter or Python conditional-formatting setter. Python public evidence uses its existing open/add_paragraph/save/reopen and returned/held/fresh owners. Preserve all existing A1 to A9 evidence requirements.

Add discriminators within the named existing tests for final assigning None after an earlier Some, named-only -> Some, lower clear across duplicates, valid caller-built marked DATA, invalid marks, Row expanded raw-only versus Cell expanded assigning, alias/default/foreign-shadow insertion, opaque invalid-escape retention on unchanged/raw replay, real Source/Publication/Styles frame/error/None contrasts and independent spare tuple/payload capacity. Keep actual dirty public append and all49 unchanged baselines. None of these added test obligations supplies runtime credit by design.

F409 owns the existing HLD04 implementation edit only during its explicit lease. The concurrent F387 writer must not edit HLD04 until F409 releases it. No additional HLD file is introduced. Independent source review and scoped/final verification remain required after implementation.

Root adopts this concrete post-F410 amendment for independent affected assessment. No source lease follows until that assessment is clean and the fresh claim/source overlap is reconciled. Original approved A1 to A9 and all named final debt remain intact.


## Q2417 and Q2425 private accounting and namespace closure

Root adopts the corrected Q2417 proposal2 and Q2425 amendment after independent clean contract pass2 and candidate pass2. The actual extracted-source baseline52106/waitff7b03 completed all five original bodies with five intended FAIL and zero ignored, no STOP. Root read the causal raw outputs and qualified full postauth61322/eb193a. These are genuine regression RED observations, not repaired acceptance. The shared helper move remains the separate behavior-neutral commit9f55f671.

The fifth production file is existing text.rs. Extend the existing private NormalizedOutputWork ledger with exactly two usize fields, property_validation_reads and property_validation_bytes, initialized to zero at its sole existing empty constructor. Add the substantive pub(crate) FieldXmlEmission::record_property_validation_read(before: usize, after: usize) -> Result<()> on the genuine existing output Arc. No new ledger, Arc, source owner, bank, allowance or public API is introduced. A real Some handle accumulates actual attempts and checked buffer displacement across calls even when emitted-output charging is disabled. None uses checked per-call local counters with no synthesized parent or persistent cumulative claim. PPr keeps its original traversal and error domain.

Count every actual table validation Reader attempt, including failed reads and terminal EOF, through that same Reader cursor. Attempt count and consumed bytes remain distinct from emitted XML. Save the original Reader Result and reached before/after positions, retain individually representable increments and sticky refusal, and return the original reached parser error before a simultaneous accounting failure. After a successful read whose accounting refuses, do not read another event, emit or retry. Preserve existing output, capture, merge and prepaid transport reservations and limits. The structural scan remains bounded by the actual carrier and checked depth/positions. No finite traversal quota or larger output allowance is invented.

Reuse the existing concrete GeneratedWordName namespace policy by exposing its declaration field, prefix_len and render at pub(crate) visibility. Also expose the existing substantive record_external_bindings_used at pub(crate), with its body unchanged, so the existing properties validation Reader events supply actual namespace uses. Before missing-owned-val Some insertion, collect real declaration scopes and original external element/attribute uses, recognized MC prefix/QName lists and xsi:type values, including absent bindings. Reserve occupied names before selecting a fresh local Word alias. Descendant local shadows retain their actual local meaning. Do not infer original meaning from merged output. None, existing-val replacement and earlier preserved Some occurrences keep their original opaque-value/error domain. No second Reader, duplicate namespace algorithm or forwarding abstraction is selected.

The two private fields live in the existing ledger allocation. Actual target layout/allocation delta must be measured after compilation, not assumed from two usize declarations. Temporary declaration scopes, unique use strings and borrowed binding pairs live for the actual validation call and have real storage costs. Preserve actual row tuple/payload-capacity charging, capture/merge buffer costs, original Source facts and all resource limits. No accounting or namespace-use observation grants Source authority. HLD04 remains the sole implementation-document file.

Existing inline controls must prove genuine Some cumulative attempts/bytes, disabled Some, None partners, failed-read prefix and original error priority, sticky overflow and unchanged PPr. Q2425 adds Some insertion and exact-byte None partners for MC value tokens, descendant names/QName-valued attributes and a real local-shadow partner. Preserve the original nine added controls and all five baseline bodies. Actual compilation, GREEN, source microscope, A1 to A9, installed/public full-input observations, actual layout/resource cost and all49 unchanged hashes remain required.

Root fullreads the corrected Q2417 proposal and original candidate disclosure at a6751b, and Q2425 amendment plus independent candidate pass2 at4cf994. Both independent affected reports have0 defects,0 smells,0 nitpicks. This selects the concrete fifth-file contract and permits one separately assigned source writer to acknowledge it before applying the exact reviewed candidate. It supplies no runtime acceptance, status completion or permission to alter unrelated worker source.
