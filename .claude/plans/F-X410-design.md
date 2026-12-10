# F-X410, Preserve paragraph cnfStyle scalar identity through attributed replay

**Status**: completed
**Sprint**: S96.1
**Size**: S
**Depends on**: none
**Test gate**: regression

## Problem and separate ownership

This distinct paragraph writer defect is separate from the observed row-attribute loss in F-X409. The causal citations below identify the claim Base18f9f949 source. Actual lower and Native source-origin RED/GREEN are recorded in local evidence below. At crates/rdocx-oxml/src/paragraph_properties.rs:1603, a val-bearing cnfStyle with additional attributes becomes a modeled scalar attribute carrier. Generated writing emits its String val at line3101. Positioned replay retrieves its attributes at line3655 but sends every attributed non-justification Empty element through parse_word_toggle at line3690. properties.rs:701 delegates to ST_OnOff at shared.rs:57. A twelve-digit scalar is not a Boolean literal, so the writer passes Off and run_properties.rs:3489 emits the off spelling instead of the original scalar. The unmodeled attrs can survive while the typed val is corrupted.

The two public inputs contain no paragraph cnfStyle. Synthetic paragraph fixtures supply this story's independent lower and Native old-source semantic RED and repaired GREEN. Its different producer and failure mode remain separate from F-X409's row/cell preservation contract.

## Spec reference

- docs/hld/07-inheritance-and-resolution.md:15, Word defaults and source ownership, modeled scalar updates retain opaque source payload.
- docs/hld/10-bindings-spec.md:1846, existing Paragraph conditional formatting through TableConditionalFormatting.
- docs/hld/04-opc-and-packaging.md, Producer read and writer authority, original context and existing source/resource custody.
- docs/hld/12-testing-strategy.md:2564 and .claude/WORKFLOW.md:406, unchanged49 output-stability gate.

Registered as Q-S961-INT-2391 in S96.1 on 2026-12-04. INT adopts val-only setter ownership with full unmodeled source retention under the standing user ruling. Independent contract closure remains required before approval.

## Approach and exact footprint

Modify existing paragraph_properties.rs only for the cnfStyle scalar-carrier branch of write_ppr_with_positioned_raw. At slot PPR_CNF_STYLE_SLOT, take the current cnf_style String directly. Retain and validate the same existing non-owned qualified attributes using the actual original/destination namespace and PropertyReplayContext. Emit the existing scalar val with its String and escaping policy. Never parse that scalar as ST_OnOff. Other genuine modeled toggles keep their exact Boolean path, and justification keeps its existing dedicated path. Do not introduce a shared arbitrary-scalar framework or change the general Boolean decoder.

For unchanged imported cnfStyle, preserve the complete original qualified source occurrence, including raw attrs, namespace declarations, child payload, comments/PI, escape/quote spelling and occurrence order. For a genuine modeled val change or clear, apply the same explicit val-only ownership policy as Candidate A: change/remove only the owned current Word val, preserving all unmodeled fields. A conflicting named flag does not authorize a new precedence decoder or normalization. Retained named-only source remains raw with typed None. No new imported grammar or expanded-element decoder is selected. If child-payload retention at this actual paragraph branch needs source-reader changes inside the same paragraph_properties.rs, they belong to this story and must preserve the old projection and Result domain.

The no-generated-event path is part of the selected existing write_ppr_with_positioned_raw operation, not a future follow-up. Before constructing its generic raw_order at paragraph_properties.rs3568, classify only PPR_CNF_STYLE_SLOT retained entries using the existing selected-attribute-carrier and modeled-duplicate flags and the current cnf_style. Keep all other slots on the unchanged replay_modeled_toggle_raw policy. When cnf_style is None, include the selected and earlier actually modeled cnfStyle occurrences in this cnfStyle-only raw emission path even though generated output has no cnfStyle Empty event. For each such occurrence, remove only its namespace-qualified owned Word val attribute. Preserve every other source byte, payload, namespace declaration and occurrence/sibling order. Remove owned val from every earlier actually assigned duplicate as well, so reopening cannot revive a cleared projection. Retained named-only and expanded raw-only occurrences keep their old nonprojecting read domain and original bytes. A clear does not manufacture a typed cnfStyle event or parse named flags.

The cnfStyle-only path emits at the existing effective raw position through the same PropertyReplayContext and original/destination namespace checks as the actual raw writer. Source mode requires its existing owner/context proof. Styles observation must account for the actual retained raw output and its reached byte interval when written, without claiming a modeled scalar assignment or generated scalar interval for None. Preserve old Result/error prefix and actual write/allocation accounting, with no retry or blanket generic filter change. Some continues to use the dedicated String event branch and source-occurrence merge described above. Same-value Some, changed Some and None therefore have concrete distinct production paths inside the same existing writer.

A5/C4 must invoke the genuine public Paragraph::set_conditional_formatting(None) on a source-origin attributed selected carrier with an earlier actually assigned duplicate, force an unrelated dirty append, and observe the existing immutable ParagraphRef getter before the mutable setter borrow, then fresh and reopened getters and full retained raw payload. The existing mutable Paragraph has the setter but no conditional-formatting getter. A retained ParagraphRef borrow cannot coexist with the mutable document borrow, so do not invent a held mutable-handle getter or new public API. Exercise ordinary and observed Source/Publication output, with named-only and expanded raw-only partners and real Boolean toggle None neighbors. Assert that no val survives on formerly modeled occurrences, no previous value revives, no opaque field is erased and no fake modeled output interval is reported. A lower scalar-only Some test cannot discharge this None criterion.

Use existing revision_xml and occurrence positions for the scalar carrier. No new public field or helper type. Existing property helpers remain consumers without product edits unless a concrete implementation need is presented to Root before broadening the lease. The production footprint is existing crates/rdocx-oxml/src/paragraph_properties.rs. Tests remain in its existing unit module, crates/rdocx/tests/integration_test.rs and crates/rdocx-py/tests/test_core.py. No new test binary or module. No required renderer production change because it continues reading the same val.

## Public contract and consumer map

| Rule | Actual consumers and policy | Evidence |
|---|---|---|
| Imported paragraph scalar | CT_PPr from_xml current reader, write_xml_role_core and positioned raw replay | Exact val and full raw payload across dirty write/reopen |
| Existing Native projection | Paragraph::set_conditional_formatting(&mut self, Option<TableConditionalFormatting>) -> (), ParagraphRef::conditional_formatting(&self) -> Option<TableConditionalFormatting> | Setter Some/None and actual pre-edit immutable, fresh and reopened views retain existing bit order and optionality |
| Dirty Native body | Document::add_paragraph(&mut self, &str) -> Paragraph | Unrelated append must force current main-part regeneration while existing paragraph payload survives |
| Installed Python | Document.add_paragraph(text: str = "", style: str or None = None) -> Paragraph, save(path) -> None, reopen | Existing binding document.rs:17840 and stub _rdocx.pyi:1585, no new exposure |
| Layout | cell_conditional_selectors at rdocx-layout/src/table.rs:2094 and applicable_table_regions:2286 | Same val-derived region behavior before/after unrelated edit and reopen |
| Existing Source/Styles | Current role-aware CT_PPr writer, actual observer slot32 and replay geometry | Same output/result through ordinary and observed writer modes, original context/fallback policy |

No public signature, enum, struct layout, stub, default, None handling, unit, exception conversion or invalidation rule changes. The fix is scalar output preservation, not a new conditional-formatting API. Genuine Paragraph setter None still clears the current typed projection without erasing imported opaque fields. Zero-length/invalid imported scalar acceptance is not expanded or normalized. Existing malformed-input errors and atomic publication remain authoritative. Raw retention is not XML schema or Word application validation.

## Dependency readiness

No dependency on Candidate A, unfinished F-X358/F-X387 or F-X394. Existing integrated property carrier and facade are the implementation baseline. None of those features grants authority to this story. Same-file Native/Python tests and HLD edits require serialized exact writer leases with Candidate A. Root must release/reconcile the frozen source/runtime guard and reauthenticate fresh integrated source before implementation. Any affected Source/Styles observer or private/current-provider behavior requires exact applicability review. No new Source allowance, cache authority, quota reset or reader replay is permitted.

## Acceptance criteria

| ID | Input/setup | Exact required observation | Existing seat/final gate |
|---|---|---|---|
| A1 | Producer-origin paragraph cnfStyle with a valid twelve-bit val plus named/foreign attrs, followed by unrelated append | The exact scalar String and all source attrs/children survive, not a Boolean off value | cnf_style_scalar_carrier_keeps_val_after_dirty_append in existing Native integration entrypoint, regression |
| A2 | Attributed scalar via ordinary/observed Source and Publication CT_PPr writers | Correct current scalar and raw namespace/payload, actual slot/intervals and original Result | cnf_style_scalar_carrier_writer_modes in existing lower unit module |
| A3 | Valid val without attrs, true/false genuine toggle neighbors, justification neighbor | Existing genuine toggle/justification behavior unchanged, no branch-wide rewrite | cnf_style_scalar_branch_does_not_change_toggle_neighbors |
| A4 | Named-only, conflicting flags, aliases/default namespace, accepted repeated occurrences and raw children/comments/PI | Full raw preservation, current typed projection and selected occurrence unchanged, no new named decoder | cnf_style_scalar_payload_keeps_order_and_context |
| A5 | Same-value setter, changed multibit setter, lower clear and public Paragraph None | Actual pre-edit immutable view, fresh and reopened val consistent, no stale previous assignment revived, opaque payload retained | cnf_style_scalar_set_and_clear_keep_nonowned_payload |
| A6 | Installed Python synthetic producer package, public append/save/reopen | Same full original paragraph payload, correct returned paragraph and source owner | test_paragraph_cnf_style_scalar_survives_public_append in existing test_core.py |
| A7 | Existing val-only layout controls and all49 baseline hashes | Existing val-only XML/layout and all49 hashes unchanged, never rerecord | integrated /verify and hash harness |

A1 must show actual old-source semantic failure at the scalar assertion before any repaired source is credited. A compiler/setup/namespace fixture failure is not that RED. Both public inputs have no paragraph cnfStyle, so they cannot supply this story's missing deciding RED. An authored source-injected fixture is local regression evidence, not a Word-produced oracle. Actual public Taylor row repair remains Candidate A.

## Test matrix

| Case | Combined states | Plausible wrong implementation rejected |
|---|---|---|
| C1 | Attributed valid scalar with two distinct enabled bits and no-edit partner, then unrelated dirty append | Unchanged raw part reuse hides wrong Boolean replay |
| C2 | Same scalar plus namespace alias/default, escaped foreign attr and raw child/comment/PI | Reconstructed attr list loses opaque bytes or wrong namespace |
| C3 | Scalar beside genuine explicit-off/on toggle and justification | Generic bypass silently changes other slot families |
| C4 | Changed Some, same Some, None and repeated physical source occurrences | Stale carrier overrides current value or clearing revives earlier value |
| C5 | Ordinary/observed Source and Publication writers plus installed Python | Only one internal serializer route repaired |

## Test plan

### Existing coverage gap and local gates

integration_test.rs:21527 paragraph_conditional_selector_survives_reopen creates a val-only paragraph and later injects extra attrs, but its final to_bytes at line21579 saves the unchanged reopened document. document.rs:35582 and35729 permit raw main-part reuse. Add the unrelated dirty append before that decisive payload/value assertion, while retaining an unchanged no-edit partner and genuine other-consumer checks. Do not merely loosen the existing string assertion or rewrite expected output to false.

The actual local all-target all-feature Clippy gate covers lower, Native and Python crates with warnings denied. A1 toA5 use the named whole lower and Native regressions above. A6 remains a final integrated fresh source-bound installed release runtime check with actual RECORD/wheel/source proof and no timing. Final integrated /verify unions parser/serializer, raw preservation, same-input consumer and binding regressions, then checks the unchanged49 baseline.

Existing extra carrier storage is already retained. Any added source payload or merge buffer is real allocation/work and must use existing actual accounting. No borrowed history may be treated as Source permission, no swallowed parser/error prefix, no post-error replay. If implementation adds a new retained allocation class or a cache-cost change beyond this existing carrier, Root must revise the footprint and controls first.

## HLD impact

- docs/hld/04-opc-and-packaging.md: describe scalar-aware paragraph cnfStyle carrier output and unchanged opaque/source authority.

Root adds the story to docs/hld/14-development-backlog.md before adopting a canonical plan. No public bindings or rendering algorithm documentation change is needed. All other HLD files remain outside the later selected implementation list.

## Risk routing

Parser/serializer triggers HLD04/HLD06 preservation and schema-order controls. Shared semantic consumers and compatibility/ordering trigger exact same-input Native/property/public append/save/reopen and current layout discrimination under differential-testing. Actual oracle versions must be pinned before any parity claim, but no external parity is inferred here. No numeric, API, crate, module, feature, binding-production or new cache-projection scope is selected. Normal integrated gates remain due once per sprint union. All49 existing hashes are expected unchanged, never rerecord. Any unexpected existing delta stops qualification and needs a separate explained behavior decision.

## Hash harness

All49 existing baseline entries must remain unchanged and never be rerecorded. Actual integrated hash qualification remains due. No product or behavioral contract changes in this heading normalization.

## Rejected alternatives

- Change ST_OnOff to accept bit strings: corrupts a shared genuine Boolean domain and still loses scalar identity.
- Special-case one known input val: misses all other valid twelve-bit selectors.
- Drop the retained attributes to avoid replay: hides corruption by causing unmodeled data loss.
- Claim the existing no-edit roundtrip test proves the affected branch: raw part reuse bypasses it.

## Implementation checklist

- [x] Registered sizeS/regression gate and canonical plan with val-only ownership.
- [x] Fresh claimed source/lease and source-origin fixtures frozen.
- [x] Actual old-source semantic RED and independently reviewed scalar repair.
- [x] Local lower6 and Native2, including observed/quota/namespace and toggle partners, pass.
- [x] Listed HLD04 mechanism updated and independently reviewed.
- [ ] Final integrated installed Python A6 and its held/fresh/reopen control pass.
- [ ] Final applicable layout, full verification and all49 immutable baseline checks pass.

## Open questions

| ID | Affected criteria | Decision | Status |
|---|---|---|---|
| Q-S961-INT-2391 | A1 to A7 | Setters own val only and preserve opaque named payload, including conflicting flags. | Answered by INT on 2026-12-04 under standing user authorization. |
| Q-S961-INT-2394 | A2, A4, A5 | Add the cnfStyle-only pre-event None/raw emission and owned-val removal path in the existing positioned writer. Preserve other slots and raw-only projection domains. | INT adopted the independent pass1 recommendation. Independent affected contract pass2 is clean, and Root adopted it after full read on 2026-12-04. |

Actual local old-source RED and repaired GREEN are recorded below. Installed qualification remains pending at the final integrated gate.

## INT registration and current design disposition

The registered size, dependency and regression gate match HLD14, CURRENT_SPRINT and BACKLOG. The design is approved after independent contract pass2 and Root closure. Fresh source/lease applicability and the ordinary implementation lifecycle remain required. Registration grants no implementation lease or acceptance. Original ignored preparation is historical source support, and this is the sole canonical design.


## Root contract closure

The concrete cnfStyle Some and no-generated-event None operations, selected and earlier assigned duplicates, raw-only projection domain, actual public setters and dirty publication, namespace/raw observation and existing storage/work gates are closed by the revised contract and independent pass2. Root read the full original draft at bf0d59, actual source and pass1 at0d0d27, and the complete pass2 in this approval turn. No product or acceptance change follows approval. The actual source-origin RED/GREEN and independent implementation microscopes are recorded below. Original baseline49 and installed consumer final acceptance remain due.

## Q-S961-INT-2402, Existing Native getter and setter borrow domains

Actual test compilation confirms Paragraph exposes set_conditional_formatting but its getter belongs to ParagraphRef. INT adopts the exact existing callable split and sequential pre-edit, fresh and reopened observations under Rust borrowing, with no new API or invented held mutable getter. Existing Python held-object observations remain due where callable. Independent API pass3 58be3502 accepted that correction before remediation. The contract correction itself supplies no runtime result.

## Local scoped evidence and final acceptance debt

Claim Base18f9f9494db40fed7f205d0b034c5a39239731a2, work/f-x410-codex. Corrected real destination fixtures against exact Base production have BUILD0 and two semantic failures, Root64192/wait1057fc, scalar false and erased opaque payload. Earlier Native old-source RED3 Root39445/wait44b195 has both real dirty-publication regressions fail. Setup/compiler failures and the intermediate namespace-fixture failures remain separately preserved.

Final repaired source has lower6 PASS Root17807/wait00ff22. Native2 PASS Root99105/wait269c91 remains applicable because the later two fixture scopes change no production or Native source. Independent working microscope pass1 33383ca2 and affected pass2 11a1ba3f each report0 defects,0 smells,0 nitpicks. Actual Root37263/wait9ca749 has workspace format PASS and all-target/all-feature Clippy PASS for rdocx-oxml, rdocx and rdocx-py, locked offline jobs2 with the pinned toolchain and Python3.12.13. No passing check is rerun for preparation metadata.

Prepare only the sprint-final-acceptance checkpoint. Keep the plan approved and delivery in-progress. Installed Python A6, final same-input layout/consumer controls, all49 immutable hashes and integrated full verification remain pending. No Word, external parity, provider completion, release or final acceptance is claimed. Root canonical scratch retains exact source images, executable copies, Cargo records and raw results under F-X410-old-source-RED3, F-X410-Q2406-fixture-phase3, F-X410-targeted-GREEN1/GREEN2 and F-X410-scoped-checks1, all dated20261204.
