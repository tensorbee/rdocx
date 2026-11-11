# F-X297 internal cell consumer and confluence contract review, pass 1

Independent reviewer: s96_parallel_readiness. Candidate author: scope_successor_design_review. Verdict: 0 defects, 0 smells, 0 nits within the bounded source-contract candidate. This does not approve the entire F297 plan, a product diff, public-output equivalence or F286 repair.

## Frozen scope and actual authentication

Read complete HANDOFF.md, REPORT.md, CALLER_ROSTER.json and SOURCE_PINS.json at `/private/tmp/s961-f297-internal-cell-callback-closure-1`, with the exact referenced current conversion, setter, routing, candidate, local publication, fallback, clone and invalidation source. Report SHA `4b581af709449ffe40c1ad15d269cb24e43485b031143384412804a78e3a719c`, manifest SHA `340927e89e6ad67dd108cb744f99f06f215585fde0926587e72e6e73954b19b0` and all five member hashes/lengths match. All25 current source/input pins match. The original F297 investigation remains byte-exact as historical input. The packet honestly identifies the separately changed draft F298 metadata, without asserting all older plan bytes still match.

No source, canonical plan, fixture, Git state, existing packet or runtime was modified. No product import, compiler, test, count case, Native action, timing or memory observation ran. Only this private review file was written. The concurrent F294 failed-import premise and its successor are outside this review and were untouched.

## Private helper and complete five-call domain

0 findings. `crates/rdocx-py/src/table.rs:2074` is a private inherent Rust helper outside the pymethods block beginning at :2120. It accepts an internal Fn, not a public Python callback. Read the complete shipping PyCell method block and rechecked all self.edit(py, ...) call sites in that domain. They are exactly :2696, :2710, :2737, :2760 and :2781. No qualified PyCell::edit call is present elsewhere in the binding source. Other table-file edit calls belong to Table, Row or TableLocation.

| Actual closure | Source-verified result and argument order |
|---|---|
| Width | Binding2695 receives converted i64. Native table.rs2749 assigns Length::emu(value).as_twips() with existing signed/truncating behavior. No new nonnegative checked API is substituted. |
| Vertical alignment | Binding2708 converts with vertical_from_int216 before helper validation. Only0/1/3 become the captured Native enum. Native2849 changes tcPr.v_align only. |
| Shading | Binding2735 performs table_color_hex280 before edit. Native2777 validates the captured String and constructs the complete new shading value before assignment. Python extraction is not inside the callback. |
| Border | Binding2747 first receives PyO3 u32 conversion, then color at2757, edge and style conversion, before helper entry. Native2789 validates width then color via checked_table_border564 before assigning only the selected edge. |
| Margins | Binding2772 receives four converted integer arguments. Native2813 checks top/right/bottom/left through checked_table_twips398 and constructs the entire margin before assignment. |

These are deterministic property setters after captured arguments exist. None calls Python, reads source/Fields, allocates relationships, consults a clock or changes external mutable state. Normal heap ownership costs remain real, but no second-only recoverable scalar validation error is supported by these five actual bodies after their first successful application to an unchanged source table. A synthetic stateful Fn or error-on-second test is an internal algorithm probe, not a Python customer callback promise. Native's separately public doc-hidden direct_body_table_cell_candidate FnOnce contract remains unchanged.

This narrows the earlier hypothetical callback discussion appropriately. It does not establish a rule for arbitrary future private closures, nor justify moving color extraction or other conversion after stale validation. `rgb_channels` at support lib.rs13 can perform Python extraction and must stay at its actual existing boundary.

## Candidate preserves current reached work

0 findings. Proposal REPORT.md:47 keeps original argument conversion, stale/current_related validation and the entire Native candidate call. Current binding table.rs2079 to2087 reaches the actual direct candidate before the optional local publisher. Native document.rs40092 first resolves the table, then tests actual LocalCellSource, row/cell and paragraph-control grammar, clones, invokes the setter and runs actual resource validation before returning Some. `CT_Body::validate_resource_limits` at oxml document.rs13604 takes a borrowed body and performs actual admission, rather than normalizing the typed table.

Proposal :50 retains the entire existing local publisher even when reuse will later be possible. Its context/alignment/earlier-proof gates precede the real after-reader at binding document.rs11797. Subsequent false gates at11804/11807/11810,11910/11913 and11964 still occur before live owner/index reservations beginning12031 and revision commit12113. A real Err must propagate as on the old path. No reader, resource check, first-error point or after-reader decline is optimized away by preselecting fallback.

Only a real Some followed by real false can reach the proposed reuse. Some/true preserves existing local publication. Native None preserves old replay, and errors preserve original refusal. The report's repeated error-preservation requirements govern this boundary. No exception is converted into a reuse success.

## Body-only physical join and existing callable composition

0 findings. Proposal :49 adds a non-erroring exact join beyond the local cached route: no Related owner, actual facade table ordinal resolving through current `content_index_of_table` to the actual body_slot, and equal original/local row and cell. The real Native method at document.rs40597 compares the current table's actual address against direct BodyContent::Table entries. It does not infer affiliation from equal model values or equal text. Binding direct_body_cell_slot at document.rs10624 checks mandatory indexed parent Body kind and one-segment path. The new conjunction therefore does not confuse two equal tables, a nested table or a facade ordinal with a direct slot. A join miss retains old replay.

Current `TableLocation::Body.edit` at binding table.rs133 uses Native table_mut and the original cell lookup. The five setters do not alter topology. The retained computed table is therefore a viable operation-local candidate for the same selected cell only under that physical join. Existing public doc-hidden commit_direct_body_table can install it into the same staged clone without a new public API or access to the private Native Table.inner. The real Native certificate still must apply to that clone. Its package Arc and ordered namespace custody are not reconstructed from Eq or bytes.

Cloning the table to preserve ownership across the consuming local helper is actual extra work and lifetime, explicitly disclosed in proposal :48/:57. It is neither an old alignment witness nor a persistent cache. No speedup or reduced allocation claim is inferred.

## Mutable-access and unsavable-memo state

0 findings. The report identifies the concrete non-neutrality of a bare direct commit. Current commit_direct_body_table at Native document.rs40139 assigns the table, calls invalidate_layout and sets unsavable_body_edit_cache to initialized None at :40150. Native table_mut39500 calls invalidate_layout, which resets that memo to uninitialized OnceLock at :27776. Both mutate DocumentModel through the existing DerefMut invalidation at :7985.

Proposal REPORT.md:51 to :52 requires the actual old table_mut access and original selected cell lookup on the staged clone after the direct commit, with original error messages and no repeated property callback. The latter invalidation restores the real uninitialized memo before adoption. Table::cell at Native table.rs2450 simply borrows the selected existing CT_Tc and does not change it. No publication, source read or callback intervenes between the proposed private assignment and that old access. The physical join/property-only topology supports the lookup's success, while the actual lookup remains present.

This is a concrete existing-callable state reconciliation. It is not a permission to ignore a memo difference. The proposal retains full staged-state, private Field, mandatory identifier and actual output/error comparison as implementation debt. Additional invalidation, clone and release work stays observable work, not free bookkeeping.

## Field, source and unchanged publication boundaries

0 findings. Ordinary Field Clone at oxml text.rs2111 calls clone_fields(None,None). Its actual clone preserves shared source at :2318 and the existing receipt/owned-child graph, without a fallible receipt producer or new parsed identity. This supports retaining an already computed typed table rather than reparsing it. It does not make Field Eq into Source authority, exclude Fields by assumption or prove every intermediate ownership allocation equivalent. The existing full after-reader and final publisher remain required.

Proposal :53 retains unchanged adopt_property_edit at binding document.rs12161: candidate assemble or full actual inventory, physical relocated-owner test, prepared mandatory indexes and candidate-specific pending pieces for noncommit success. Otherwise it uses existing save-equivalent Conservative fallback, commit and install. No resetting or keeping old cache by address replaces those decisions.

The Related path remains untouched under proposal :61. Its actual TableLocation refresh at table.rs94/138 reaches Native story_table_model/edit_story_table36337, real qualified parse and replace_story_content(ContentFragment::table). That source/namespace/Field/resource/error path cannot be replaced by a modeled Body table. Native certificate/grammar failure, controlled/nested route, wrong physical join and any future unproved callback stay on their actual old path.

## Limits, remaining proof and handback

0 findings in the declared limits. The five-call deterministic closure and bounded existing-method composition are sound source inputs for a precise ordinary engineering amendment. They require no new user callback-policy question. The report does not assert implementation, same-output proof, reduced resource usage, source approval or a whole F297 provider gate.

Actual old/new controls still need to cover each shipping setter and reached branch, first errors/conversions, equal distinct tables/physical joins, source allocation replacement, real Field/private state, initialized/uninitialized memo state, full30 mandatory identifiers, owner/index/revision/held/fresh and save/reopen behavior. The disclosed clone/capacity/root lifetimes must be measured or compared as required, not omitted from memory reasoning.

In particular Normal Some/local success, BindingPieces omission's full publisher and Native LocalCell omission's None-before-callback route remain distinct. The candidate alone cannot derive the erased earlier block/context witness, prove all-mode callback/read/error/resource confluence, repair28 mandatory-ID differences or repair302-byte raw output. All25 modes,31-field/30-mandatory state, Source/private identity, constructor/key/carry absence, lifetime/calibration and final RSS obligations remain unchanged. No comparator normalization, endpoint rename, shadow model, epoch or source allowance follows.

Root must separately adopt any precise bounded ordinary contract and obtain actual implementation/equivalence evidence before F286 consumes it. The previous F297 report remains raw historical source input with this narrower callback-domain clarification supplied by the independently reviewed new packet. This review ends with this file.
