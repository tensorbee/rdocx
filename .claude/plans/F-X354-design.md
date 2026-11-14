# F-X354, Write generated note items with only destination-missing namespace bindings

**Status**: draft
**Sprint**: S96.1
**Size**: S
**Depends on**: F-X342
**Test gate**: regression

Private normal read-only design by Codex /root/contract_337. No per-story F354 custody HANDOVER exists at the inspected custody root. Read original s961-f342-design-1/HANDOVER.md first and the approved canonical F342 provider. Only this candidate and F-X354-HANDOVER.md are written, with no source lease, product/prototype/Cargo/probe/target/canonical/status/commit change. Another actual author must review the contract.

## Problem and actual evidence

F342's F1-footnote-pict witness adds a new footnote to a part holding retained VML picture content. The new wrapper redundantly closes Word/relationship bindings already held by its actual destination root. The actual witnessed part is1214bytes/hash eedf41d4, two redundant generated footnote declarations, saved/reopened on both historical Base/prototype. The fixture is custody probes/fx342_probe.rs:585-595 and original logs/proto-probe.log:1333-1341. This is inherited observation, not a new current-source execution, endnote result or fixed GREEN.

Current Native document.rs:18225 serialized_note_fragment writes one note inside a synthetic full notes part, reads that source-root scope and closes it onto the selected item at18241. The additive footnote publisher32663-32705 later appends it under a different actual destination root. The scoped companion18245 uses actual model/source/lineage producers, selects an item and closes its source scope too. Existing generated endnote/special-item callers share the ordinary helper. Existing producer note XML is outside the removal rule.

## Spec reference

- docs/hld/14-development-backlog.md:9807-9819, registered Q-S961-INT-66, S/F342/regression and ordinary/scoped additive plus endnote helper coverage.
- docs/hld/04-opc-and-packaging.md, namespace scope/preserved XML and scoped publication around2940-2978, plus existing note identity/additive publication contract.
- Approved canonical F342, emitted-scope-only retained-run/pPr publication, Source-role behavior and F354/F355 outside findings. It does not fix generated note wrapper closure or grant final replay scope.
- Existing Native serialized_note_fragment/in, append_story_fragments_to_root18450, append_story_sources_to_root18492, flush_dirty_related_story_models_in32630-32752 and ordinary create_endnote_at41132-41206.

## Dependency readiness

F342 contract is approved, actual implementation remains pending. Claim requires its actual completed LOCAL/source ancestry and policy, not approved prototype files. Current ordinary Native document075a539d and lower document27d5427f define source inspection only. F342's corrected prototype/r3 evidence remains at its actual boundary with lexical producer preservation and explicit harness deltas, not an F354 gate. Representative F342-composed ordinary/scoped note proof is required before this candidate's approval. No target dependency is held or assumed available.

## Public and compatibility contract

No public signature, note ID/reference allocation, relationship resolution, separator/continuation-special ordering, text/value or API surface change. Existing add_footnote, create_footnote/create_footnote_at and create_endnote/create_endnote_at keep their current arguments/returns and publication behavior. Existing template/scoped additions preserve current Field/source/lineage admission and fallback. Python/WASM/CLI add no dedicated method. Actual existing delegates need final qualification where exposed.

Only generated wrapper closure changes. Newly generated footnote/endnote item declares a binding only when its actual destination root does not already bind that prefix to the same URI. Absent and rebound bindings remain locally closed. Aliased destination roots do not imply canonical w is bound. No main-document writer-root guarantee is assumed for a note part. Default namespaces and qualified attribute namespace rules remain unchanged.

All old note items/root attributes/retained paragraphs/raw content, even redundant producer declarations, remain byte-preserved. Only the new generated wrapper's known closure attributes are eligible for removal. Unknown producer attributes, quote/entity bytes, source scopes and inner declarations are untouched. An error leaves staged package/reference/model unchanged. Intended output delta is removed redundant generated closures, not QName/value/identity change. No release/version choice or current harness result.

## Approach

Use existing Native document.rs and existing tests, no new public type/API/module/file/trait/generic/feature. Keep source-model note creation and lower closure/source policy unchanged. At actual append destination, read its qualified root/scope from the same actual bytes used by story_append_position, including Start/Empty root expansion and BOM/declaration. Never infer scope by part filename or a synthetic notes writer root.

Add one substantive private policy helper, proposed signature:

```rust
fn generated_note_namespace_edits(
    fragment: &[u8],
    kind: StoryKind,
    destination_scope: &BTreeMap<String, String>,
) -> Result<Vec<FieldSourceEdit>>;
```

It accepts only a known newly serialized note-wrapper result at its existing internal call sites, validates the qualified expected footnote/endnote root, inspects root namespace attributes and returns surgical lexical removals where destination has the identical prefix/URI. The wrapper is generated, not an arbitrary producer-note root. Required local rebinding, foreign/default bindings and every nonnamespace byte remain. Start/Empty attribute ranges and quotes are taken from actual parser/source spans with physical displacement, never rebuilt with Attributes or normalized quoting. Empty edits preserve the actual carrier under its current producing/transport contract, no invented authority.

For ordinary generated additions, apply these exact wrapper edits before final append and validate the combined destination part through its existing checked reader. A standalone item need not bind a prefix already supplied by its real parent, but no newly unbound item is claimed as an independently admitted document. Existing producer-root fragments and replacements keep their current path unless the actual wrapper is proved generated.

For scoped additions, retain the existing complete admitted generated item Source until final assembly. Omit only the planned declaration ranges while composing parent plus selected generated Source pieces into the actual bound destination. Do not materialize/re-admit a stripped unbound Source between those steps, and do not lower a scoped carrier to untracked bytes. Existing Source compose/repeat reservations and constructor/correspondence maps remain authoritative. A private substantive generated-note append path may consume this plan alongside actual parent/item Source ranges, reusing existing StoryAppendPosition logic. Its exact factorization is a prototype gate, not a new lower public API.

The same helper is the ordinary/scoped rule owner. Do not reuse a broad recursive declaration stripper across retained descendants. Do not broaden generic append_story_fragments_to_root or append_story_sources_to_root into cleaning arbitrary producer fragments. Scoped context/source ownership/sticky rejection occurs at existing producing boundaries, and required missing xmlns remains generated syntax without renewing Original/current input.

### Callable consumer closure

- Footnote additive flush32630-32705 knows actual existing root and generated additions, so supplies destination scope after actual source/lineage selection. The zero-addition path remains unchanged.
- Ordinary serialized_note_fragment callers create_endnote_at41203/41205 and shared missing-note-special insertion41311/41411 must use the actual destination part scope, not a global default.
- The new-part full notes writer32707-32740 already emits a complete root. It is a negative/control path, not an existing-parent append optimization.
- publish_fragment_note_staged_in41930-42022 accepts imported/generated sources for append/replacement. Preserve current producer-note/replacement semantics. Only an explicitly known generated wrapper may use this rule, with actual relationship-owned destination, no blanket cleanup of note_xml.
- Existing scoped helper tests61088/106678 supply explicit current destination contexts and cover both StoryKind values. No public scoped endnote capability is invented merely because a direct helper test passes.

## Consumer map

| Rule | Consumer | Current identity/source boundary | Proof |
|---|---|---|---|
| Generated ordinary note | Additive footnote flush and explicit endnote creation/specials | Current actual root, generated wrapper, old note bytes retained | A1-A4 |
| Generated scoped note | serialized_note_fragment_in and final bound Source assembly | Actual reader/initial lineage, no foreign/new ingress | A3/A7 |
| Generic note import/replacement | publish_fragment_note_staged_in | Existing relationship/owner/source policy, no new root stripping | A5/A8 |
| Full new part/no additions | Existing complete notes writers/no-op append | Existing root declarations and copy/no-op behavior | A4/A8 |
| External surfaces | Existing Native/binding delegates | No new APIs or flags | A9 |

## Behavior contracts

| Input | Required result | Actual evidence |
|---|---|---|
| F1 generated footnote under matching w/r root | No duplicate generated w/r declarations, actual VML/relationship QName unchanged | Historical two-duplicate failure only |
| Missing or rebound destination prefix | Generated wrapper retains/redeclares necessary URI | Unperformed |
| Producer note/root declarations | Exact old bytes remain, no recursive cleanup | Source constraint, actual proof pending |
| Scoped additive Source | Same semantics with actual role/copy/sticky checks | Unperformed representative composition |
| Shared endnote/special helper | Same actual-destination rule, unchanged IDs/order | Source caller inventory only |

## Acceptance criteria

| ID | Input/consumer | Expected observation | Local/final evidence |
|---|---|---|---|
| A1 | Original F1 retained VML footnote plus add_footnote | Two witnessed generated root duplicates removed only, saved/reopened values/references/old bytes unchanged | Actual provider-Base RED/fixed GREEN pending |
| A2 | Destination w/r/v/o/alias/default absent,same,different scopes | Only identical destination bindings omitted, required rebinding/QName meaning retained | Independent scope scan and exact affected attributes |
| A3 | Ordinary/scoped generated footnote/endnote helper | Same intended wrapper closure without unbound intermediate re-admission or Source loss | Actual Source factory/compose/provenance controls pending |
| A4 | Empty/Start root, new part,0/1/many additions, separator/continuation items | Correct note identity/order/root expansion, no unused new closure on unchanged paths | Actual public endnote/footnote calls and root checks |
| A5 | Existing producer note, raw nested declarations, quoted foreign attributes/entity values | All producer lexical bytes and expanded names preserved | Exact current source spans, negative descendant-strip variant |
| A6 | Both edit orders and save/reopen followed by another addition | Same final qualified output, existing notes unchanged | Existing-entrypoint public matrix |
| A7 | Original/current/generated/foreign/sticky and known Field note | Actual roles retained, paid composition/refusal unchanged, no equality-based ingress or budget renewal | Existing current Source integration tests |
| A8 | Generic imported/replaced note, malformed/root/owner/source mismatch and no additions | Existing errors/fallback/no-op and atomicity unchanged, no generic XML cleaner | Valid positive and characterized refusal controls |
| A9 | Existing public/binding scope and surrounding package | Same note/reference text and IDs, no new methods, only declared namespace bytes change | Local Native plus final installed/binding/whole risk union |

## Test matrix

Use all original F1 facts, footnote/endnote ordinary/shared helper, scoped source and matching/missing/rebound roots. Cover aliased root and local foreign binding, retained VML/relationship content, Start/Empty root, no additions/new full part,0/1/many notes, actual generated specials and unchanged producer note XML. Test root-only surgical edits with mixed quotes/entities, unknown inner XML and namespace preservation. Both mutation orders and save/reopen are required. Raw well-formedness/expanded names and current note reader are distinct checks, not a full schema/native application claim.

Named mutants: M1omit destination plan restores F1duplicate declarations. M2drop every w/r declaration breaks absent/rebound controls. M3recursively strip matching descendants breaks producer bytes. M4use synthetic/main writer-root scope breaks alias/different root. M5apply ordinary bytes path to scoped Source fails role/copy/refusal controls. M6strip or admit unbound intermediate before bound assembly fails explicit Source/namespace consumer. M7affect generic imported note or change IDs/special order fails preserve/control rows. Actual compile/semantic outcomes and exact restoration remain future obligations, no inferred kill.

## Test plan

Test gate regression. Place public regression fx354_generated_notes_use_actual_destination_namespace_scope in existing crates/rdocx/tests/regression_test.rs, private ordinary/scoped root-plan tests in existing document.rs module. No new tests file/binary. At actual F342-complete claim capture exact source/config/cwd/manifest/unique target and port assertions before product edits. Existing APIs must produce genuine semantic RED where still failing, compile failures/new helper absence are not RED. Then fixed scoped GREEN, meaningful variants/restored output and affected controls, fmt/check/strict changed-crate clippy/prose/adapters and independent microscope.

Before design approval, representative actual provider prototype must prove scoped final-assembly constructor/map validity and root-only lexical edits. No such prototype is run here. Genuine LOCAL, if explicitly used for a dependency-prefix checkpoint, requires actual source-bound A1-A9/nonexternal gates, independent zero findings, integrated ancestry and status policy. Final whole Native/Python/source/native Word/font/hash49/CI/three-host risk union remains due and is not duplicated per story.

## HLD impact

- docs/hld/04-opc-and-packaging.md: generated footnote/endnote wrapper closure uses actual destination scope while all producer note bytes and scoped Source publication/reservations remain unchanged. No generic cleanup or main-root assumption.

## Risk routing

Serializer/shared namespace/source publication triggers HLD04/HLD06 preservation/order reading, destination alias/rebinding and lexical producer controls, ordinary/scoped same-input composition and paid/foreign/sticky proof. Public behavior correction requires exact expected deltas and final unchanged49baseline check, with binding/source/native risk union. No public API, unit, crate edge, layout/font or quota change.

## Hash harness

Expected49entries unchanged unless an actual generated-note sample exercises the exact correction, which must be declared/reviewed before verification. Never re-record any baseline. No current run or passing hash result is claimed. F342's intentional sample deltas retain their separate provenance.

## Rejected alternatives

Strip all redundant note XML, use main-root guaranteed prefixes, remove required rebound declarations or feed untracked bytes into scoped append. Each violates producer or Source boundary. Increasing a budget or changing the note writer's full new-part policy does not repair actual-destination closure.

## Open questions

| ID | Recommendation | State |
|---|---|---|
| Q-F354-1 | Root-only generated wrapper edits based on actual destination scope, one ordinary/scoped policy owner | Recommended, representative actual provider prototype required |
| Q-F354-2 | Defer scoped omission until final parent-bound assembly, no unbound intermediate Source or new lower API | Hard constructor/map/caller closure gate before approval |
| Q-F354-3 | Keep imported/replaced producer notes and new complete-part path unchanged | Source scope recommendation, positive/negative controls pending |

Standing user ruling allows INT to adopt recommendations without another question. No new finding/API is registered by this draft.

## Implementation checklist

- [ ] INT direction and actual F342 contract/source reconciliation, representative ordinary/scoped prototype and private append-factorization closure.
- [ ] Different independent contract reviewer, then INT approval. Approval is not actual provider completion.
- [ ] Claim after F342done/source ancestry/policy and explicit source lease, exclusive tree/target.
- [ ] Genuine public Base RED/controls, reviewed existing-file implementation, all A rows/meaningful variants/restoration and HLD04.
- [ ] Scoped checks and independent microscope until0defects0smells0nitpicks, normal prepare/integrate.
- [ ] Final integrated/source/binding/native/hash/CI/compatibility gates, no push/baseline shortcut.

## Contract closure

The generated-versus-producer boundary, real destination scope and both ordinary/scoped/endnote consumers are explicit. Existing callee/signature and proposed lexical plan are concrete, but actual final assembly/source constructor applicability and representative provider proof remain hard approval blockers. No product fix, prototype GREEN, mutant, independent approval, LOCAL or final acceptance is claimed. End of normal phase at F-X354-HANDOVER.md.

## INT draft adoption

The INT adopts root-only generated-note closure against the actual destination scope and deferred scoped omission during final parent-bound assembly. Retained producer notes remain outside the removal rule. These recommendations do not close the representative private assembly and constructor-map gate. The plan remains draft and unapproved, actual F342 completion and independent contract review still required.
