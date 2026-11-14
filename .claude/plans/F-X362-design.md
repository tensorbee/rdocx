# F-X362, Borrow qualified template inventory Source ranges

**Status**: draft
**Sprint**: S96.1
**Size**: M
**Depends on**: F-X331, F-X363
**Test gate**: regression

This is the sole private candidate for INT adoption, not a canonical approved plan. The designer owns only the prospective Native delta in the existing F353 composition tree. Frozen F353 lower/core/event/Field source is unapproved and unchanged. The shipping provider must be independently demonstrated against actual current canonical lower source. The earlier six-control stage is superseded by seven focused authority/resource controls,78affected template regressions and the unchanged49entry hash harness on the exact final composed source. The seven include one design-only assertion of the inherited BOM refusal. That assertion is evidence of a separately routed defect and must be replaced by the F363 positive control before shipping. The six actual carrier/resource controls remain required. Canonical-lower LOCAL qualification, dependency reconciliation and independent review remain due.

## Problem

Canonical db5c0e19 `copy_template_source_range` at document.rs:19334 composes and finishes inventory bytes. `retain_template_source_range` at19350 separately composes the same range into a Source. Program constructors at19458-19459 and19491-19492 and Item constructors at19611/19636 duplicate inventory materialization. Actual canonical function bodies match the executed F353 predecessor, hashes15163d3f,88d6560e and5cca830e. This is a private inventory ownership problem. Actual parser-required selected Source and output production remain real work.

The same inventory family needlessly emits the current body through `template_raw_sources_scoped` and `template_note_identities`. These reads may reuse an actual retained producer only after current model, package storage and operation proofs. Opening identity alone does not establish a current model revision.

## Spec reference

- `docs/hld/04-opc-and-packaging.md`, Producer read and writer authority. Source comparison confers neither writer staged permission nor new input authority.
- `docs/hld/10-bindings-spec.md`, checked template owner/source coordinates, staged publication and original formatter locations.
- `docs/hld/14-development-backlog.md`, F-X362 acceptance and F346/F350 consumer ownership.

## Approach

Replace the two Program storage members and Item raw bytes with the private concrete `TemplateInventoryBytes` enum in existing template.rs. The two existing cases are `Scoped { parent: Arc<ScopedWordSource>, range: Range<usize> }` and `Unscoped(Vec<u8>)`. No public API, trait, generic parameter, module, file, crate or flag is added. The two private storage types change only within Native template preparation. Existing Program Source ownership already carries the same concrete Source type. The lower Source and WordSourceMap layout and auto-trait behavior are frozen. No registry RefCell, callback or mutable authority enters a published map.

Exact private methods are `bytes(&self) -> Result<&[u8]>`, `scoped_piece(&self, relative: Range<usize>) -> Result<Option<(&ScopedWordSource, Range<usize>)>>` and `select(&self, operation: &mut ScopedWordOperation<'_>, relative: Range<usize>) -> Result<Option<ScopedWordSource>>`. Bounds use byte offsets, reject reversed or escaped intervals and use checked addition. Empty selection is legal. Unscoped selection returns None through the existing genuinely unscoped branch. Scoped selection validates and charges the actual parent interval through existing composition. No method creates Original/current/Field input roles.

The existing constructor accepts the actual Arc reference alongside the operation. It requires the StorySource byte slice to be the identical Source storage, then validates the concrete operation and sticky state with existing empty composition. It retains only Arc metadata and ranges for inventory. Namespace closure, parser-required ownership, selected fragment normalization, repeat and output assembly continue through charged producers.

Share the complete existing flush equality decision in `current_main_model_matches_package`. It includes complete current document/root/section comparison through existing retained actual parser or exhaustive block proof, with the existing complete parse fallback. `template_current_main_inventory` additionally requires the current package Arc to be the actual paired published Arc and validates the Source with its operation. Read reuse also retains the existing document resource preflight BEFORE recursive current-model equality. The same actual package pair with a directly constructed over-budget model produces the old producer resource error. Missing preflight is actual RED101 and restoring the existing call is GREEN7. This is an internal model resource-negative, not a claimed valid public mutation or opening witness. The initial synthetic cached-equality experiment was rejected by an existing debug fresh-parse assertion and is explicitly non-authoritative, retained separately. First original pairing uses existing lineage `original_part_source`, which requires actual frozen package Arc membership. Equal replacement bytes and names cannot create that pairing. Existing generated publication pairing is retained only at actual publication.

Read-only note inventory retains an exact qualified cached layout when available. Otherwise its existing whole-source owner scanner uses the actual physical retained parent coordinates. Actual emitted bytes still use ordinary selected/normalized producers. An unavailable freshness proof retains the existing emitted path or refusal, never a new literal scoped fallback.

## Consumer map

`CONSUMER-AUDIT.md` enumerates all40 compiler-discovered typed locations, including existing tests. The discovery intentionally removed old members and obtained69 diagnostics. Later all-targets check passed. The audit is part of this candidate.

| Rule | Actual consumers | Ownership and coordinates | Lifecycle |
| --- | --- | --- | --- |
| Physical inventory | prepare_template_source_programs_in and all five Program/Item constructors | Actual Source Arc with parent-absolute intervals | Initial and repeated body/header/footer/note/table/control/textbox inventory |
| Parser reads | parse_program, validate_program_numbering and nested recursive parsing | Existing parser-required absolute selections and namespace closure stay paid | Parse and validate before callbacks/publication |
| Replayed production | replay_program, repeated fragments, gap/prefix/suffix assembly, empty cells and imported table framing | View-relative request translated to exact parent-absolute selected interval | Evaluate, import, copy and serialize |
| Main read reuse | template_raw_sources_scoped and template_note_identities | Complete current model plus exact package Arc and same operation | Read before and after mutation/publication |
| Publication | template_publish_program_source, template_publish_program, scalar publication and actual flush | Existing owner comparison, schema/namespace and staged publication remain | Serialize/save/reopen |
| Formatter context | existing item locations and field/scalar context | Retained original ContentLocation is unchanged, never synthesized from new offsets | Callback occurrence and copied owner replay |
| Public surfaces | legacy, versioned and formatter template entry points | No signature changes and no new Python/WASM/CLI exposure | Native implementation only, final binding consumers stay in sprint union |

## Behavior contracts

The actual carrier-only all-targets check passed. Composed Native controller completed3 tests, with explicitly observed6 large successes,3 opaque refusals and3 D3 successes. Process success does not override the opaque controller outcomes. The9 successful DOCX artifacts passed independent bookmark, target, section binding and tag checks.

After body reuse, all9 successful namespace-expanded element/attribute/text/tail graphs and non-XML parts equal carrier-only output. Picture packages remain byte-identical956265db. In a future implementation commit, use a separate labelled behavior commit with an explicit expected XML-declaration/unused-xmlns delta and Tests/Harness trailers. Six D3/note packages intentionally retain the current physical main serializer framing instead of normalization caused solely by inventory: XML declaration and unused xmlns declarations differ. `body-artifact-diffs.json` records the exact differences and `body-expanded-graph-comparison.json` records semantic comparison. This is an explicit expected serializer delta requiring independent review and its own labelled behavior commit. Semantic graph equivalence is not byte identity. The49-entry harness is expected unchanged and must be run, never re-recorded.

The opaque32 refusal is a real parse_program paragraph selection at template.rs:1142. An earlier progress update mislabeled that function and was explicitly corrected before this candidate. Exact attempted Field demand4191 encounters its own key balance2029. Refusal observes185 attempted copies,775355 attempted Field bytes,184 completed copies and771164 emitted bytes equal the allowance. Body borrowing did not remove that genuine parser cost. No allowance or unrelated-key grant changes are proposed. The F339 late-header note fixture still refuses expanded-owner provenance and remains a separate cross-story rider.

The first authority pass was1PASS/2FAIL. Main model/package/foreign checks passed. One fixture used an unregistered reached Field and was corrected to the actual scoped reader plus returned-Field preparation. Revision3 then passed4controls. Revision4 proves paid-copy counts17/17/17 for0/1/20inventories and passes current/generated absence controls, but its growing zero fixture expected no preserved SectPr item and fails that assertion. The corrected growing matrix subsequently passes all6controls. Actual0/1/8/32 paragraph inventories retain identical AST, locations and ranges against the unscoped consumer, including the preserved SectPr item. Actual current and generated carriers do not enroll equal copied current records or Original parts. Existing affected template regressions pass78/78. All failed runs remain retained.

The actual BOM matrix observes identical unscoped/scoped offset138 refusal before carrier construction, while plain same-input variants succeed. Raw table/row/cell positions134/141/147 disagree with the unchanged direct-table helper output131/138. Eleven complete scanner/callee bodies are byte-identical to canonical source. This is canonical helper execution in an explicitly composed binary, not a separately built canonical Native artifact. INT owns intake and routing. The provider has not patched that helper.

## Dependency readiness

F-X331 is genuinely LOCAL complete at891151da, product71b2cb7d. Q-S961-INT-87/F-X363 is registered as the separate physical BOM table-child offset provider. Its draft/approval/completion are pending. F-X362 now formally depends on both providers and cannot be claimed before their actual completion. The prospective composition is pinned against its reviewed source. F-X362 approval and implementation readiness still require actual current-canonical reconciliation, an independent contract review and the explicit LOCAL provider gate below. Unapproved F353 APIs and credits are not F362 prerequisites. F353, F346 and indirectly F350 consume this provider only after actual completion. F360 grammar and F339 producer closure remain separately owned. The F363 repair is not silently included in this Native delta. Its current inherited BOM refusal remains recorded until that separate provider lands.

## Acceptance criteria

| ID | Input or setup | Required observation | Local discriminator and status |
| --- | --- | --- | --- |
| A1 | Qualified actual parent, zero/one/many nested owners | Inventory retains same Arc/range without another Source XML copy | Carrier identity PASS, reached-Field0/1/20budget17/17/17PASS |
| A2 | Body/header/footer/note/table/control/alternate/textbox roots | AST, physical owner identity, bytes and callback locations retain existing meaning | Compiler audit complete, public9-success checks complete, complete unit matrix pending |
| A3 | Selected/gap/prefix/suffix/fragment output | Exact relative-to-absolute mapping and actual paid production | Nested offset and finite paid-budget controls PASS |
| A4 | Same bytes at another buffer or operation | Equal contents cannot qualify storage or operation authority | Main-source and nested carrier controls PASS |
| A5 | Model-only tab/break/cache override/direct assignment | Old publication is declined despite held source or preserved owner scope | Actual public and direct mutation matrix PASS, including save/reopen |
| A6 | Package-only replacement and namespace/root changes | Old actual pair does not qualify new storage or changed model | Equal package replacement and namespace/save/reopen controls PASS |
| A7 | Current/generated/mixed/partial ranges | View retention grants no new input or Field ownership, no unrelated key spending | Native current/generated record and Original absence controls PASS, unchanged lower adversaries retain separate provenance. Remaining per-Field semantics belong to the frozen F353 provider, no carrier role promotion is inferred |
| A8 | Repeated inventory and growing owner sets | No extra copied Source work and no budget renewal | Actual0/1/20inventory17/17/17paid-budget and growing0/1/8/32paragraph-item controls PASS. Separate growing physical-owner-set calibration remains due |
| A9 | Real mutation/import/normalization/write | Existing charged copy bound, sticky error and atomic publication remain | Actual opaque refusal retained, finite paid production/sticky controls and resource preflight RED-GREEN PASS |
| A10 | Unscoped callers | Existing owned byte fallback remains real data | All-targets compile complete and explicit fallback control PASS |
| A11 | Canonical current lower provider without F353 changes | Genuine LOCAL proof independent of prototype event/credit APIs | Named gate below pending, independent review must approve before claim |
| A12 | Final integrated consumers | Full Source/resource/native/binding/risk riders remain | Sprint union pending, F339 late producer separate |

## Test matrix

Use risk-based combinations of zero/one/20 inventories, zero/one/many owners, physical body and related parts, nested table cells, scoped/unscoped, foreign operation and equal bytes, actual generated/current/Original sources, partial boundaries and invalid ranges. Compare same retained parent before/after actual public add_tab/add_break, direct Field cached result, normalized result, direct candidate assignment, namespace/root edit, package replacement and successful save/reopen. Hold the old source and an unchanged document while querying the edited document. No unsupported variation may recover authority by contents, part name or borrowed parent presence.

## Rejected alternatives

- Duplicate rawVec and Source repeats the observed materialization.
- An empty rawVec beside a parent pointer misrepresents data.
- Opening token or owner identity alone misses fact-changing publications.
- Name/byte-equality origin recovery or fresh Source ingress would mint authority.
- Increasing allowance or borrowing another Field key would hide genuine work.
- New public borrowed Source reader is outside this provider contract. If exact required owned parsing remains a separate blocker, retain its charge and request a separately routed contract decision.

## Test plan

**Test gate**: regression.

The proposed genuine LOCAL provider gate is `f362_inventory_reads_do_not_pay_or_renew_real_field_copy_allowance`, `f362_carrier_keeps_actual_parent_offsets_and_rejects_foreign_storage`, `f362_current_main_inventory_requires_current_model_package_and_operation`, `f362_current_inventory_keeps_resource_preflight_before_read_only_borrow`, expanded physical-owner/context/generated controls and existing affected template/source regressions, all ported and run on the actual current canonical lower operation in a newly claimed worker with its own target. Add public PAGE/form body inventory controls under actual canonical current lower. This gate does not depend on unapproved F353 event/credit/core changes. INT and independent contract review must explicitly approve the exact gate before claim.

For semantic RED, preserve the actual old Native duplicate-materialization producer result and port the canonical old helper with identical inputs/profile. Absence of the new private carrier type at compile time is not semantic RED. Run targeted mutants with exact restoration: equal-value storage admission, omitted operation/sticky validation, lost parent offset, escaped interval acceptance, an extra charged inventory copy, omitted full model freshness, package byte equality replacing Arc identity, name-only first-ingress recovery and literal output in place of paid selection. Each must die on a discriminating observable test. Scratch final affected regressions pass78 and hash harness passes49 with identical baseline SHAa15fbb00 before/after. Full final integrated regression remains mandatory. The seven tested Native mutants are actual semantic kills with exact restoration. M1 storage identity, M2 operation/sticky validation, M3 parent offset, M4 view escape, M5 added inventory copy, M6 model freshness and M7 package storage identity each fail a named observable assertion. M1 orchestration initially read the wrong outer driver status and is explicitly adjudicated from cargo101 plus5PASS1FAIL. The corrected driver propagates cargo exit. All0-status normal groups were independently checked by actual cargo status and test summaries. No compile failure counts as a kill. The later single resource preflight does not invalidate these valid-model controls, and final restored7/78/alltargets/hash checks pass on the final identified source.

Final sprint retains `/verify --full`, independent microscope until zero defects/smells/nitpicks, actual integrated Source/resource controls, relevant binding/WASM/packaging risk union, NativeAll/PythonAll plus quiet RSS/timing, Word session, hosted CI, SemVer union and later sprint lifecycle. No new external oracle comparison or timing claim is made by opt1 semantic scratch runs.

## HLD impact

- docs/hld/04-opc-and-packaging.md
- docs/hld/10-bindings-spec.md

## Risk routing

Matched rows: parser/serializer, cached read facts/projections, performance/bounded optimization, shared semantic behavior and grammar/scope. Preserve byte-exact unknown XML, namespace/schema owner checks, actual mutation/held/fresh/save/reopen facts, deterministic work-bound controls and the final integrated resource/native/binding union. No public API, dependency graph, flag, font, unit conversion or binding surface is added. Read the router's OPC and PresentationML preservation rules and existing template/Source contract. Timings/RSS and external/native behavior remain final integrated evidence, not inferred from opt1 semantic results.

## Hash harness

Expected49 entries unchanged. The actual scratch harness passes all49entries with baseline SHAa15fbb00 unchanged before/after. The six explicit D3/note serializer framing differences are separately declared and reviewed rather than silently classified as byte identity. Final integrated harness still runs. Any unexplained delta blocks adoption. Never re-record.

## Implementation checklist

- [ ] Complete actual authority/context/current-source proof matrix and paired RED/GREEN.
- [ ] Review the exact Native-only delta against actual integrated canonical Source and approved F331 provider.
- [ ] Independent contract review explicitly approves the genuine LOCAL gate.
- [ ] Implement only after normal approval and claim, with a fresh worker and exclusive target.
- [ ] Run targeted semantic mutants and exact restored checks.
- [ ] Complete HLD impact, required scoped verification and unchanged49-entry harness.
- [ ] Independent microscope passes reach0defects,0smells,0nitpicks.
- [ ] Preserve all final integrated consumers and existing F339/F353/F346/F350 riders.

## Open questions

No new product choice is requested. INT adopted the qualified inventory split. The exact final composed source has the recorded controls, seven actual semantic mutants and49entry scratch harness. Shipping evidence still due includes the F363 positive discriminator, complete freshness/generated/context matrix, current-canonical lower LOCAL proof, affected mutant applicability or reruns on reconciled shipping source, current integrated hash harness and independent contract review. These are verification obligations, not permission requests. The candidate remains draft until F363 design/readiness, the exact current-canonical LOCAL boundary and independent contract review are resolved. The successful composed results do not mark either provider done.

## Exact final evidence and remaining boundary

Own physical tree `/private/tmp/s961-f353-design-1/tree`, exclusive target `/private/tmp/s961-f353-design-1/target`. Rust1.97.1-aarch64-apple-darwin, locked/offline/jobs2, stack8388608, TEST and DEV opt-level1. This is semantic evidence, not timing/RSS/native/Word acceptance. Every Cargo group authenticates cwd/manifest/target and seven source hashes, checks all four frozen lower/core/Field guards before/after, and retains exact commands/config/logs.

Final Native document SHA135bfbe0cf20652581b37348e45bba23c4cc6be7fdd1be63ebb33f22a67002fc. Template SHAc1df8a83a36f63af387deea561f0078671b3811c020af1b5ee8bd91c93551d4b. Final unit artifact35ec925a8261403bdf6bdb7221bea1c5439c4fcf2dd7a075eda80ed66af3121d. Resource RED artifact0cb4691776aabb815fa31ce15b11687d7d5e67e12a8ed769c62e4dbfd1d387b6. Final public9successful artifacts are byte-identical to the preceding body-reuse9successful outputs. The independent check explicitly records3required opaque artifacts absent, corresponding to observed refusals, and does not claim all12success.

Successful last-observed copy checkpoints are picture1141/94108bytes, note1021/83434bytes and D3 71/8620bytes. These are checkpoint observations, not an asserted final aggregate count. Opaque authoritative refusal remains185attempts/775355attempted bytes/184completed and771164emitted=allowance. F339 late producer4to8allocation provenance failure is separately retained. No original acceptance or final rider is removed.

Remaining actual paragraph read boundary: lower template_replaceable_texts takes only `&ScopedWordSource`, reaches actual parse_source_paragraph_with_properties and TextWalk and registers reached Field roots. Native still has to produce the owned paragraph and close namespaces. Existing row read similarly accepts only owned Source and constructs its checked wrapper. No existing range-aware grammar read was found at these actual callers. A new borrowed lower reader or proven planning reuse would require its own explicit contract decision and must preserve actual reader/resource/role provenance. This provider retains that genuine paid cost.

The growing0/1/8/32 test varies paragraph items inside a physical body, not distinct physical owner parts. Do not relabel it as a many-part complexity result. The composed public corpus has exact small D3 and40-copy picture/note plus32-copy opaque cases, with their different inputs explicitly pinned. Final LOCAL qualification must add the same picture/note producer at1/8/16/32 distinct copies with source-copy observers, repeated model versions and raw/qualified fallback comparisons. No linear timing, RSS or scan-complexity claim follows from the current samples. This remains explicit implementation verification debt, alongside canonical lower and independent contract approval.

## INT draft adoption and concrete shipping boundary

The INT adopts the private carrier and qualified current-main read reuse direction under the standing user ruling. This canonical draft remains unapproved. The immutable frozen checkpoint is s961-f362-design-1/checkpoint-20261114,264manifested files. Its complete consumer audit is retained there under design-and-evidence/CONSUMER-AUDIT.md. Composed source and test-only scaffolding must never be applied wholesale over current canonical source.

The private constructor is proposed as `template_inventory_range(source: &StorySource<'_>, range: Range<usize>, scoped: &Option<(&mut ScopedWordOperation<'_>, &Arc<ScopedWordSource>)>) -> Result<TemplateInventoryBytes>`. `prepare_template_source_programs_in` accepts the corresponding actual Arc reference and performs exact source-storage and operation validation before constructing any scoped view. The constructor validates the requested parent interval. All call sites must pass the actual retained same-operation parent, never construct a replacement from equal bytes. The precise shipping signatures and bounds must be demonstrated on current canonical lower before approval. This is an existing Native private contract, with no new lower API.

The compiler audit covers actual parse_program, validate_program_numbering, flattened_execution_items, replay_program_blocks, restore_paired_copy_root, fragment_root_start_tag_end, replay_program, prepare_chart_edits, exclusions, render_grammar, template_require_cell_source, template_publish_program_source, template_import_repeated_blocks, template_require_cell_paragraph and template_publish_program, plus existing test consumers and all Program/Item constructors. A successful all-targets build is an inventory aid, not proof of owner correctness. Direct offsets, callback locations, scoped and unscoped bytes, paid selection and output tests remain required for these consumers.

Current canonical ScopedWordSource already owns bytes and operation identity and exposes as_bytes. Current TemplateMainSources already carries actual package/source pairs, and existing lineage original_part_source owns first-ingress qualification. Reconciliation must use those actual facilities. No frozen F353 credit/event/Core extension becomes a prerequisite or is silently ported. Equal current records cannot become Original input by retaining an Arc. No current-main model comparison may waive the resource preflight or manufacture a new publication pairing.

Approval blockers are B1, actual current-canonical lower carrier/read-reuse proof including a genuine semantic old-producer RED and reconciled callable signatures, B2, complete physical-owner and current-model-version calibration, B3, F363 approved provider contract and composed positive controls, and B4, independent contract review approving the exact genuine LOCAL gate. Approval cannot be inferred from the scratch49entry harness or seven composed tests. Claim still waits for actual F331 and F363 completion.

The separate parse_program paragraph selection and row grammar reads remain owned and paid. Their opaque32 refusal is not repaired or waived by F362. Any subsequent planning reuse or new borrowed lower reader needs a distinct explicit contract decision, actual provenance proof and independent review. F353 retains responsibility for its unresolved admitted opaque case. No increased allowance, unrelated-key credit or cached parser result is authorized here.

The six D3/note main-XML serializer framing changes are expected behavior deltas requiring independent review and a labelled implementation commit. Expanded graph equality does not authorize repinning a byte baseline. Final49entry baseline remains immutable. HLD04 must describe the actual qualified borrowed-read and paid-output distinction. HLD10 must describe retained physical owner and callback locations, current model/package invalidation and unchanged public refusal/publication rules.
