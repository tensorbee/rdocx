# F-X410, Preserve paragraph cnfStyle scalar identity through attributed replay

**Status**: approved
**Sprint**: S96.1
**Size**: S
**Depends on**: none
**Test gate**: regression

## Problem and separate ownership

This is a distinct source-determined writer hazard, not the observed Taylor row-attribute loss and not an actual RED result. At crates/rdocx-oxml/src/paragraph_properties.rs:1603, a val-bearing cnfStyle with additional attributes becomes a modeled scalar attribute carrier. Generated writing emits its String val at line3101. Positioned replay retrieves its attributes at line3655 but sends every attributed non-justification Empty element through parse_word_toggle at line3690. properties.rs:701 delegates to ST_OnOff at shared.rs:57. A twelve-digit scalar is not a Boolean literal, so the writer passes Off and run_properties.rs:3489 emits the off spelling instead of the original scalar. The unmodeled attrs can survive while the typed val is corrupted.

The two public inputs contain no paragraph cnfStyle. No public diagnostic, compiler or runtime outcome is credited to this candidate. Its different producer/consumer and different failure mode warrant a separate small story, allowing independent old-source semantic RED and repaired GREEN without conflating it with Candidate A's observed attr loss.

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

Proposed finite later local compiler gate is cargo check -p rdocx-oxml -p rdocx --all-targets --all-features. Proposed regression selectors are the A1 toA5 whole tests above. A6 uses a fresh source-bound ordinary installed release runtime with actual RECORD/wheel/source proof and no timing. Final integrated /verify unions parser/serializer, raw preservation, same-input consumer and binding regression concerns, then checks the unchanged49 baseline. No commands are authorized or executed by this draft.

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

- [ ] Root registers sizeS/regression gate and one canonical plan, adopts exact val-only ownership.
- [ ] Fresh lease/source context and discriminating source-origin fixture frozen.
- [ ] Actual old-source semantic RED and independently reviewed scalar branch repair.
- [ ] All current lower/Native/observed/installed regressions pass, genuine toggle neighbors unchanged.
- [ ] HLD mechanism updated and integrated49 stability remains exact.

## Open questions

| ID | Affected criteria | Decision | Status |
|---|---|---|---|
| Q-S961-INT-2391 | A1 to A7 | Setters own val only and preserve opaque named payload, including conflicting flags. | Answered by INT on 2026-12-04 under standing user authorization. |
| Q-S961-INT-2394 | A2, A4, A5 | Add the cnfStyle-only pre-event None/raw emission and owned-val removal path in the existing positioned writer. Preserve other slots and raw-only projection domains. | INT adopted the independent pass1 recommendation. Independent affected contract pass2 is clean, and Root adopted it after full read on 2026-12-04. |

The actual old-source RED, repaired GREEN and installed qualification remain pending. This is a contract remedy and grants no source lease.

## INT registration and current design disposition

The registered size, dependency and regression gate match HLD14, CURRENT_SPRINT and BACKLOG. The design is approved after independent contract pass2 and Root closure. Fresh source/lease applicability and the ordinary implementation lifecycle remain required. Registration grants no implementation lease or acceptance. Original ignored preparation is historical source support, and this is the sole canonical design.


## Root contract closure

The concrete cnfStyle Some and no-generated-event None operations, selected and earlier assigned duplicates, raw-only projection domain, actual public setters and dirty publication, namespace/raw observation and existing storage/work gates are closed by the revised contract and independent pass2. Root read the full original draft at bf0d59, actual source and pass1 at0d0d27, and the complete pass2 in this approval turn. No product or acceptance change follows approval. Original baseline49, source-origin RED/GREEN, installed consumer and ordinary independent implementation microscope remain due.

## Q-S961-INT-2402, Existing Native getter and setter borrow domains

Actual test compilation confirms Paragraph exposes set_conditional_formatting but its getter belongs to ParagraphRef. INT adopts the exact existing callable split and sequential pre-edit, fresh and reopened observations under Rust borrowing, with no new API or invented held mutable getter. Existing Python held-object observations remain due where callable. Independent affected assessment is required before product remediation. No semantic failure or runtime success is supplied by this contract correction.
