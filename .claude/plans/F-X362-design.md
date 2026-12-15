# F-X362, Borrow qualified template inventory Source ranges

**Status**: completed
**Sprint**: S96.2
**Size**: M
**Depends on**: F-X331, F-X363, F-X393, F-X405
**Test gate**: regression

INT approves the operative consolidated contract on 2026-11-30 under the standing recommendation-adoption ruling, after the genuine independent whole-contract pass1 reports zero defects, zero smells and zero nitpicks. The reviewed prospective plan is SHA-256 `5a5cc21783b2123ee8257336d0d9574d9015beb033efee8cc63e4da25b34d493`, and the review is `.claude/reviews/F-X362-whole-contract-pass-1.md`, SHA-256 `93b573a4dabf0bd83de8413702e225d114c9a2386f0ba1f988e10cad1d5f99dd`. This approval record supersedes historical draft and design-approval stops below without changing the operative mechanism, acceptance, tests or provider contracts. Actual claim still waits for completed integrated F331, F363, F393 and F405 with the required genuine LOCAL ancestry. No source authority, implementation, runtime, funding, LOCAL or final-gate credit is granted.

This canonical plan remains draft. The final current canonical contract closure and Q-S961-INT-1673 reconciliation govern the complete proposed implementation, API, provider, Result, work, test and HLD contract. Earlier narrower scope/signatures, private-source authorization and approval/readiness stops are historical where explicitly superseded there. All recorded source, failure, runtime and review evidence retains its original epoch. Approval requires a different whole-contract review. Claim separately requires actual integrated LOCAL predecessors.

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

F-X331 is genuinely LOCAL complete at891151da, product71b2cb7d. F-X363 is genuinely LOCAL complete at61972860, product116c3ced, with its F364/F365 prerequisites integrated. A formal F362claim must inherit both actual provider source ancestors. The current private design2 export remains8e2b2cf6 and predates actual F343/F363 composition. Its prototype evidence is explicitly bounded and must be reconciled, without whole-file porting, before approval or claim. F362remains draft and unclaimed. F353/F346 and indirectly F350 still require its eventual genuine integrated LOCAL gate. All final provider and consumer riders remain pending.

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

- docs/hld/03-architecture.md
- docs/hld/04-opc-and-packaging.md
- docs/hld/10-bindings-spec.md
- docs/hld/14-development-backlog.md

## Risk routing

Matched rows: parser/serializer, cached read facts/projections, performance/bounded optimization, shared semantic behavior and grammar/scope. Preserve byte-exact unknown XML, namespace/schema owner checks, actual mutation/held/fresh/save/reopen facts, deterministic work-bound controls and the final integrated resource/native/binding union. The selected lower additions are four public methods and two opaque public types, with explicit Native early-read error-order impact. Apply public Rust API/auto-trait and three-host SemVer/F321 review. No dependency graph, flag, font, unit conversion or binding API is added. Read the router's OPC and PresentationML preservation rules and existing template/Source contract. Timings/RSS and external/native behavior remain final integrated evidence, not inferred from opt1 semantic results.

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

## Current read-context amendment, Q-F362-B2-CTX1

The actual current canonical-lower carrier prototype has bounded paid-output memo evidence, not full physical reader or first-ingress reuse. Paid-product1runs16PASSplus unchanged physical reader hardRED. Its real owner sets1/8/16/32across three model versions retain one paid Source output per model and exact repeated output/AST. Historical composed49harness and78regressions are not executions of this current candidate. No old Source success or quota is inferred from the new metadata proposal.

Actual read-role-tests1has one observational test with ten successful single-run move-path consumers. Its ordinary Text move optimization does not force a nonzero append, so it cannot refute missing read-role correspondence. Actual separate read-role-tests2compiler0/observationalchild0has nine successful consumers and one old-normalized plus notes-family refusal. Both old paid factories succeed2/2with identical output bytes. The retained FIRST model/source/package/frame and full frozen Field/input records stay exact. Both real ledgers are nonsticky before the consumer. After same-Source notes read returns0notes, actual two-Text-run normalized consumer returns template text copy exceeds selected input work, making Text sticky while Word remains nonsticky. The independent physical-reader notes consumer succeeds. This is a real counterexample to proposed general reader eligibility, not ten consumerGREEN or a separately established shipping public regression. It belongs to existing F362A7/A8/A9/A11andB2, with no duplicate story or permission waiver.

The successful notes reader replaces the same Source read_facts with an empty body. The old from-read producer then reconstructs companions from the current installation. Visible bytes, parser success, same ModelArc/SourceArc and nonsticky Word state are therefore insufficient qualification. There is no existing Native-reachable exact read-facts installation identity. General physical reader eligibility remains STOPPED. Ordinary paid memo fallback for reader inputs remains unchanged. First-ingress and every skipped producer effect are still unproved.

### Explicit proposed additive read-identity API

The INT adopts the following as a draft mechanism direction under the standing ruling, not API/design approval or Source reuse permission:

```rust
#[doc(hidden)]
#[derive(Clone)]
pub struct ScopedDocumentReadIdentity {
    operation: Weak<()>,
    installation: Arc<()>,
}

impl ScopedWordOperation<'_> {
    pub fn source_document_with_read_identity(
        &mut self,
        source: &ScopedWordSource,
    ) -> Result<(CT_Document, ScopedDocumentReadIdentity)>;

    pub fn document_read_identity_is_current(
        &self,
        source: &ScopedWordSource,
        identity: &ScopedDocumentReadIdentity,
    ) -> Result<bool>;
}
```

The fields are private. There is no public constructor, Default, attachable token getter, numeric generation, byte access or authority method. Mint a fresh identity jointly with the exact successful document-read facts installation and return it with that actual parsed model. Never query a later installation and attach it to an older model. Its operation Weak does not retain a ledger, model, Source or registry. Cloning retains only the same comparison identity. A retained installation Arc prevents address reuse from reviving an old identity.

The checker first preserves the existing Source operation-membership error. For a valid Source, stale/missing/different/family-replaced or foreign-operation identity returns false. It compares the actual current document-installation token under the same facts mutex. It mints no token, changes no facts, enrolls no input, grants no role/allowance/work and clears no error. A true result is a facts-installation statement only. Both real sticky ledgers, actual resource admission, Field registration/preparation, publication and all other producer effects remain separate mandatory checks.

Every successful replacement invalidates the prior installation. Another document read gets a new identity, while successful paragraph/notes/comments replacement leaves no current document identity. A successful legacy source_document call must also retire any previous identity. Failed reads preserve the actual existing facts and errors, and retain an identity only when its exact associated facts installation actually survives. Do not infer that unrelated mutable registry or role state survived merely because that identity remains current. Preserve all existing failed-read side effects and error ordering.

Prefer minting the new Arc only for the new identity-returning reader, with a shared concrete existing read/install path, so legacy callers need no unused identity allocation. This is not a feature flag or a quota. The new successful API adds one small ordinary allocation whose cost/lifetime must be measured and disclosed. No Source copy ledger is changed. Implementation must demonstrate old/new reader equivalence and exact failure/install ordering before this choice is approved. No public borrowed parser or range-reader API is added by this proposal.

Actual intended Native producers are TemplateMainSources::read_document and the scoped package-loader read used by Field fragments. Wrap the actual returned CT_Document ONCE into the existing DocumentModel and retain that same value Arc with exact SourceArc and jointly returned identity. Return the same handle to direct callers. Carry the scoped loader identity through its actual opening_pair construction. Hinted/reused-model branches receive no fabricated reader identity. This necessary model/source pairing is not sufficient reuse authority and does not skip the old paid factory.

### Required closure and unchanged blockers

First prove the proposed identity contract in a separate metadata-only prototype: actual joint reader/model pairing, old/new source_document output and side effects, repeated reads, Source clones, all family replacements, failed reads, foreign Source/token operations and retained token lifetime. Reproduce Q-F362-B2-CTX1with the old normalized consumer unchanged and identity stale, preserving its Textsticky/Wordnonsticky outcome. Do not repair that control by restoring old roles, adding allowance or substituting physical Source. Thereafter independently review public signatures/auto-traits/compatibility, resource costs and the remaining sufficient eligibility domain before considering a reuse implementation.

No Source or public API prototype is supplied by this prose. No general read bundle, factory skip or renewed credit is approved. A1-A12/B1-B4, all original/current/physical/first-ingress/context/owner/model/callback/namespace/schema/atomicity controls, nine mutants, current F343/F363 composition, independent contract/microscope, genuine LOCAL provider, HLD03/HLD04/HLD10and final Source/resource/Native/Python/CLI/WASM/Word/hash49/CI/three-host SemVer/F286/RSS/timing/risk/fullverify/review/delivery remain pending. The earlier Native-only risk text is historical where this amendment proposes lower Rust API exposure. Existing49baseline bytes remain immutable.

## Actual private read identity and generated feasibility reconciliation

INT read complete read-identity2 and generated-feasibility2 handovers, authenticating all42members manifest8a7bc2d5 and all63members manifestca0b9294 respectively, plus their actual preserved executed artifacts eaea1223 and042abdba. These are existing private design2 executions on Base8e2b2cf6, not current canonical source. The identity amendment above now has a bounded metadata prototype, while public API approval, sufficient reuse eligibility and current-source reconciliation remain unresolved. No new Source phase follows this evidence adoption.

Identity1 compiler101 was test setup, not semantic evidence. The one-expression identity2 correction preserves production and old tests. Actual lower compiler0 has zero diagnostics. Six selected new tests and four old controls pass. Joint model/token installation, clone/repeat/legacy retirement, actual family replacements, failed wrong-root preservation, foreign Source error order and token lifetime are reached. The token handle is16bytes and one successful new reader creates a shared installation Arc, with no legacy identity allocation. This does not measure private record padding, allocator overhead, total parse allocation, RSS or timing. Parity covers the enumerated observed models, complete emitted bytes, input/publication ranges and family counts, not every internal role or registry effect.

The same unchanged substantive QCTX consumer executes ten cohorts: nine succeed and normalized-source plus successful notes replacement refuses selected text work, making Text sticky while Word remains nonsticky. Both old paid producers actually succeed in every cohort with equal590byte output. The identity correctly becomes stale after notes replacement, and also after a successful legacy read whose consumer succeeds. Staleness is therefore an installation fact, not a generic refusal theorem. No role restoration, extra allowance, physical substitution or skipped producer repairs the discriminating control.

Generated-feasibility2 changes only appended Native test code. Its actual compiler0 retains one new unused-import warning, so it is not a strict gate. The new observational function passes while the prior physical-reader assertion still fails. Twenty cohorts execute146attempts:50complete pipelines, six first repeat-copy refusals and90later sticky stops. All56attempts reaching Field preparation compare equal, so actual change-gated Field installs are zero. Checked cache8 controls exercise admitted edits and output, not changed-result installation. Paid-fresh and manually retained generated sources have different later refusal stages. A current physical identity survives actual resource refusal and is insufficient output authority. Preserve these differences rather than claiming equivalent first-error behavior.

This test-only manual retention supplies no production memo, sufficient dependency certificate, Native opening-pair flow or physical first-ingress reuse. Existing public identity signatures remain draft pending independent compatibility/auto-trait/resource review. The physical-reader failure, skipped producer effects, actual current F343/F363 composition, complete A1-A12/B1-B4, nine meaningful mutations, strict gates, independent contract/microscope and every final rider remain pending. All private Source, Cargo and target ownership ended.

## Independently reviewed bounded read-identity API direction

Actual later API contract pass1 by nonauthor331 reports zero defects, zero smells and zero nitpicks, reportecc06a2d. INT read the complete report and reauthenticated all10contract/358source pins and original packet identities. The reviewer disclosed earlier Arc/range inventory carrier authorship and no contribution to the distinct later identity type/two-method proposal, implementation or tests. This pass excludes that earlier carrier design. Prior reportb36202ed remains a bounded nonimplementation-author conformance audit with its signature-author disclosure, not independent API approval.

Adopt the clean independent conclusion for the exact Clone-only type and two signatures as an additive metadata API direction. The export is rdocx_oxml::document::ScopedDocumentReadIdentity through the existing public document module, with no crate-root re-export, Native facade or binding method. Doc-hidden remains public Rust exposure for the final SemVer/package union. Required arguments, private fields, no Default/Eq/constructor/getter and existing legacy reader signature remain as specified. Auto-traits follow the concrete Weak/Arc fields statically, not an executed thread test or a stable16byte ABI promise. Actual current-source owner auto-trait/compatibility checks remain due.

The identity certifies only that facts installation. It cannot certify that a caller retained or left unchanged the jointly returned mutable model. Native must preserve that exact model/source/token flow and independently prove freshness, role/work and every skipped producer effect. A successful checker observation is not a lock or a future-validity capability. A later mutable operation read may invalidate it. No factory skip, new role, restored ledger, renewed allowance or general read bundle is approved.

Retained tokens own their installation Arc and an operation Weak. They retain no model, Source or registry values, but the Weak keeps the operation identity control block allocated after strong ownership ends. Caller-retained tokens therefore have real ordinary metadata costs. The single successful new Arc allocation, sharing and16byte handle observations do not measure private padding, allocator headers, complete parsing allocation, OOM behavior, RSS or timing. Preserve existing poison panics and ordinary allocation failure behavior without inventing a recoverable atomic OOM contract.

This bounded signature-direction adoption is not full F362 approval, a current-source port or a sufficient reuse predicate. Plan remains draft. Physical-reader hardRED, Native opening-pair propagation, first-ingress and role/debit equivalence, current F343/F363 composition, A1-A12/B1-B4, nine meaningful mutations, HLD03/04/10implementation, strict gates, independent current implementation review and every final rider remain pending. No Source continuation follows this review.


## Current producer-effect diagnostic boundary

INT read complete eligibility3 and producer-effects-readiness1 recipes and handovers, authenticating the latter four members against manifestb674b4b1. No existing sufficient physical-inventory predicate was proved. The exact complete2437byte indented source_model_document_from_read method hashes cba9c5b1 in current lower document3863 and independently equals the identity2 method byte-for-byte. Earlier eligibility3label6a206847 retains its original attributed hash boundary, which the later preparation did not reproduce. This is no transitive old-design/current-source equivalence.

The intended physical202/factory0 repair removes unnecessary inventory normalization. Every historical constructor debit is therefore an observation, not automatically a mandatory future replay cost. Actual parser, selected Source copy, namespace, Field and output production work remains real and charged. A future hit must preserve actual consumer roles, sticky state and first errors under the approved contract. An intentional difference caused only by eliminating unused production needs explicit independent review. No budget increase, new input role, restored facts, producer bypass or sufficient predicate is approved here.

A bounded private current-source test-only diagnostic is authorized on export4a9b8c37, with its own new physical tree and exclusive target. Only existing lower document.rs and text.rs receive cfg(test) observations and tests. No identity API port, production helper or changed old call, argument, signature or error order is authorized. The exact twelve cohorts cover the same two-Text/PAGE fixture, baseline/notes replacement, physical/generated carriers and actual Text/PAGE consumers, plus foreign and separate real Text/Word refusal controls. Both old paid producers still run. Observe actual effects before deciding which downstream consumer requires them. No factory skip or physical-reader acceptance follows.

Snapshots are diagnostic primitives, never permissions. Use already borrowed read facts and lease.work, with no reentrant facts lock, Arc upgrade, payload clone or guard across a producer step. The one narrowly permitted nested capture-to-receipts metadata lock applies only to isolated nonconcurrent healthy test cohorts and releases both guards before real execution. It is not a concurrency certificate. Disabled hooks return before observation. Strip all additions to recover old source exactly. Actual compilation, premises, stage outcomes and errors remain pending until the named check and targeted lower-lib batch execute and are authenticated.

F331 and F363 now have actual integrated genuine LOCAL completion, unlike the historical early readiness notes. Formal F362 approval/claim and full current Native opening-pair, physical first ingress, A1-A12/B1-B4, meaningful mutations, strict gates, HLD and independent full reviews remain due. This diagnostic does not waive the original physical202/factory0 discriminator or any final Source, Native, binding, Word, hash49, CI, SemVer, F286, RSS/timing, full verification, review or delivery obligation. Plan stays draft.


## Actual current diagnostic execution and bounded runtime receipts

The current test-only diagnostic preserves the original producer and all old tests by exact removal inverse to lower document3863 and text77b. Base1check0/build101 is only Result-serialization setup failure. Its immutable392membersfdfc4df3 retain zero runtime credit. Two separately granted new-test fixes yield Base2document125dd062/text956b and actual check/build0, executable835b545b,407members5227b40f. No identity API or product helper is ported.

Eight actual main cohorts use294physical bytes, not the historical202fixture. Both real paid factories run and return590normalized bytes each time. Baseline physical/generated Text succeeds. After actual notes replacement, physical Text succeeds while generated Text refuses selected-input work with Text sticky and Word clear. Four actual PAGE consumers prepare, emit, close, repeat, finish and parse cache7. These declared assertions pass, without claiming every consumer succeeds or either factory is skipped.

The first subsequent listing has a lost wait from a supervisor race and remains unqualified. Separate runtime3 and4 packets retain real foreign and purity execution plus their original command-observation gaps. INT separately accepts those already completed functions through persisted direct absolute executable/argv/cwd, actual kernel/ps process identity, actual wait0, exact selected stdout and unchanged source/dependency/artifact guards. Late defunct or shortened ps commands are recorded as unavailable live argv, never invented. The old lost wait is not repaired. These bounded semantic rulings confer no timing/RSS or general process-policy exception.

Actual Text-only reservation refusal permits the old Word producer but refuses the real Text consumer with Text sticky. Actual Word-only reservation refusal makes the producer refuse normalized preflight work. Both cohorts qualify in runtime4. Runtime5then runs only the two unchanged foreign/Field-sticky guards, both pass. Thus twelve cohorts, one snapshot-purity function and two old guards have qualified evidence across the original packets and explicit rulings, not one newly relabelled whole batch. No cohort is repeated for process-display cosmetics.

All358inputs/5062tracked paths/56dependency outputs and the same executable remain exact through these runtime phases. Nonconcurrent snapshots are not a concurrency certificate. Exact effect classification, initial preparation/first-ingress applicability, numeric Text work not actually observed, sufficient physical reuse and actual Native behavior remain unresolved. No physical202/factory0, quota, role, parser/selected-copy cost, error-order, full contract or final acceptance obligation is waived. Plan stays draft.


## Current producer and metadata prototype reconciliation

INT fully read current unprepared1 and CURRENTmetadata1 handovers, authenticated all433 and507 respective members, and all1332 members of immutable pre-identity custody5418f4bd. Original prepared producer calls registered input before measurement. The later unprepared four-case aggregate omits only that initial preparation. Both Text cases and physical PAGE pass. Generated PAGE reaches actual later preparation and then refuses in source_model_body_item_from_read with the original normalized-result work error. Its allowance remains0 with no original interval before that producer, unlike physical PAGE actual1183. Aggregate101 means three passes and one reached refusal, not an all-GREEN gate. Shared document_source and all real body writers remain paid. No fixture substitution, early registration, swallowed error or allowance repair is authorized.

The separately authorized current metadata prototype is lower document.rs8894d399 and unchanged diagnostic text956b0a31 on original4a9b8c37 private export. Its six owned-hunk inverse recovers complete565b18fa, all old diagnostics and exact production from-read2437byte methodcba9c5b1. The exact previously independently reviewed Clone-only public direction is unchanged. The current prototype explicitly locks Source facts before extracting local reads. The earlier INT preservation claim is false under Rust assignment evaluation, as D1 below records. Successful joint reader alone creates its installationArc, legacy allocates none. Real family replacements retire installations. No Native, Field, core, template or library-root change occurs.

Actual scoped check0 and fresh:false lower build0 supply executablef41bdc09,56dependency outputs and guarded358compiler/5062tracked inputs. Six identity functions, four old controls and the unchanged prepared eight-case aggregate pass. The unchanged unprepared aggregate retains its actual3PASS/1generatedPAGE refusal. Controller0 records all twelve independent selected functions, not complete desired behavior. Every child has actual direct Popen binding, kernelPGID, observed UID/start and final wait with no timeout. INT authenticates all507members a341bd55 and retains all failed prior attempts.

A new actual mutable-returned-CTDoc test changes a Text value while installation identity remains true and Source bytes remain unchanged. The identity is only current-facts metadata. It cannot certify model immutability, package/frame correspondence, resource eligibility or permission to skip a producer. Actual lifetime and parity tests establish only their asserted model bytes, publication vectors and family shape, not all private counter equality or allocator/RSS totals. Doc-hidden remains additive public API requiring final compatibility and packaging qualification.

All holds ended at the current metadata seal. The next phase is read-only current Native pairing readiness only, with no Source or Cargo grant. Historical physical202/factory0 remains hard and unqualified, never replaced by current294/590 diagnostics. Full A1-A12/B1-B4, sufficient eligibility, actual current weak model/Source/installation/frame association, Native inventory behavior, mutations, scoped gates, HLD, independent full contract/microscope, integrated LOCAL and every final rider remain pending. This sole plan stays draft and no canonical product implementation, claim, status, delivery ledger, baseline, push or tag action follows.


## Actual current-port independent pass1 and INT D1 correction

Actual fresh nonauthor contract_362_fresh reports1defect0smells0nitpicks, b59bda71f699ccfc33eb0bb10be97a058b267ffb2685602d792c1c844b306b43. INT fully read the report and independently reauthenticated all10639frozen paths with zero drift. All review ownership ended. D1 is in-scope current private F362 remediation, not a new canonical shipping behavior claim. No bounded approval or Native Source grant follows this failed pass.

D1 correctly identifies the INT's false lock-order ruling. Original assignment evaluates its local reads lock/take on the right side before its Source-facts assignee. The current port reverses those acquisitions. Rust Reference assignment evaluation order confirms RHS first. INT adopts restoration of the actual original evaluation and poison priority, including guard lifetime through the assignment, without inventing a public deadlock, changed ordinary Result or already executed poisoned-input observation. Historical packet and custody claims remain immutable, with this explicit correction appended rather than overwritten.

First perform a separately granted tests-only actual private-reader poison discriminator with a disabled ordinary cfgtest injection, preserving production8894d399 and every old assertion. A named actual failure must distinguish the Source mutex becoming poisoned under the reversed order from original RHS-first preservation. This is an injected internal panic-order test, not public input reachability. Preserve its constructor, caught panic, Source-facts state and actual outcome before minimal production remediation. Restore only the successful-install sequence after authenticated RED, with joint-only identity allocation, parser/publication/resource stages, existing expects and all unrelated behaviors unchanged. Rebuild affected metadata observations and retain the exact unprepared3PASS/1generatedPAGE refusal. Any setup failure stops before Source correction.

A genuine clean different-author pass2 remains required after remediation. Current Native necessary-pair proposal has no additional finding in this bounded review, but is neither compiled, approved nor sufficient eligibility. Full F362 A1-A12/B1-B4, actual current Native weak pairing and two real consumer gaps R1/N1, physical202/factory0, full contract/mutations/HLD/strict/formal LOCAL and all final riders remain pending. Story stays draft, no ledger, Source authority, role, quota, baseline, push or tag action.


## Actual D1 regression and minimal repair, independent pass2 pending

INT fully read D1-tests1HNDa1c44725 and authenticated all400members47fb4411. Disabled one-shot cfgtest injection poisons the actual fresh local read-facts mutex under its guard. Real initial model/Source/current identity/TwoText/PAGE premises pass. The next real joint reader panics at its local lock expect. Under old Source-first production the Source mutex is actually poisoned, prior installation survives and shape2,0,false is unchanged. The desired Source-healthy assertion fails101. This is an injected internal panic discriminator, not public input reachability or all-ledger atomicity. Production8894 and every old assertion remain exact at RED.

INT fully read D1-fix1HNDab44e2d3 and authenticated all511members38f9e428. Product817f5c88 changes only the successful-install block: acquire named local guard, take facts, acquire Source guard, retain the same joint-only identity/install path, assign, drop Source then local guard before return. Exact inverse recovers tests1ccb07b13, with the entire poison test/hook and old tests unchanged. Original production from-read2437cba and other357compiler/5061tracked inputs remain exact.

Actual check0/build0 and fresh:false47dd03a2 supply56dependency outputs. All28children have actual waits and no timeout. The unchanged poison test passes with Sourcepoisonfalse, priorinstallationtrue and the same caught local-lock panic. All six identity functions, four old controls and prepared aggregate pass. Unprepared aggregate still has exact3PASS/1generatedPAGE later normalized-work refusal and exits101. Total13functions are12zero plus that one retained diagnostic101, not an all-GREEN suite. No quota, role, Native, paid-writer or public-shape change occurs.

The original507packet, failed400packet, prior misleading claims, report1and new4member ruling supplement7c22a117 remain immutable. This authoritative correction records actual repaired ordering and demonstrates its bounded poison behavior. The same fresh nonauthor must independently audit pass2 before any necessary-pair direction approval. No clean review, sufficient eligibility, Native implementation, full F362 approval, formal claim, LOCAL or final rider is supplied here. Story stays draft.


## Actual clean bounded current-port and necessary-pair pass2

Same actual fresh nonauthor pass2 reports0defects0smells0nitpicks, e1477c7167832692630f2371e22f152aea57563ec0b6b792c75d186769e6f6e2. INT fully read it and independently reauthenticated every11554frozen path with zero drift. D1 is resolved by exact original local-first acquisition, guard lifetime and drop boundary plus the unchanged actual poison discriminator. No confirmation pass is required. All review ownership ended before any further remediation or Source continuation.

Adopt the clean bounded conclusion for current lower metadata817f5c88 and the exact necessary Native/Field pair direction6bd1c344, preserving prior API-direction attribution. This is not full F362 approval, a sufficient physical inventory predicate or current Native compiler/runtime evidence. The Native source lease remains with F338, so no Native pairing Source is granted here. R1 actual raw consumer effects and N1 note-inventory main validation/work/first errors remain explicit gaps from the fully read three-member eligibility packet89e0e6c8, recipe dd7a7c89. Identity and allocation correspondence still confer no Source role, model/frame validity or work allowance.

Next work may refine a bounded lower-only actual raw-consumer diagnostic without Native edits, but requires a separately named Source scope and writer slot. Physical202/factory0 and every A1-A12/B1-B4, current Native/Field/eligibility/consumer, namespace/callback/resource/atomicity, mutation/HLD/strict/full independent/formal LOCAL/final obligation remain pending. This sole plan stays draft. No ledger, baseline, push, main merge, tag or publication follows this bounded acceptance.


## Actual necessary Native pair and remaining-control continuation

After F338 returned its Native lease at its existing F352 blocker, the private F362 author adopted only reviewed F371 Native hunks to exact6ba15d67 before pairing. Actual Native025e6650/Field3057acc0 bind weak model/Source allocation identity to the jointly returned lower installation token. The gateway stays exact. Lower817f5c88/text956b are unchanged. No cache, inventory hit, writer skip, early preparation or work/Source permission is added. Weak metadata and shifted allocation points have real cost. A normal-code unused identity warning remains unhidden, so no strict pass follows.

INT fully read original513packet HANDOVER9ca0b4de and separate clarification6b284d96. Five NEW tests were adapted from historical pair-test references. The original blanket no-fixture-port sentence was false and is explicitly corrected, without rewriting the packet or changing old original fixtures. Actual check/build0 and fresh:falsef0778735 supply538 dependency outputs. Six new pair tests and five old factory controls passed with actual waits. Shared handoff-factory tests are not full public Field import traversal. Paid294/590 tests retain real Text success and stale-installation generated Text refusal, not historical202/factory0 success.

Listing12 then failed supervisor qualification because early getpgid was unavailable after fast child exit, despite direct absolute Popen binding, actual psPID6459/PGID6459/UID501/start, exact one-member stdout and actual wait0/no timeout. Separate INT ADJUDICATION2be754c5 accepts listing membership only, with the absent observation and original AssertionError/controller exit1 preserved. No live argv/cwd or launcher PPID proof is invented.

Runtime3HANDOVER4727f78d and103members237e98bf complete the ten remaining runtimes, with nine new listings. All19 launched children actual wait0/no timeout, exact one-test output and complete source/artifact guards. INT independently authenticated all103members and all19 identity/wait/guard/stdout receipts. The earlier eleven runtimes and listing12 were not replayed. Combined selected coverage is21 across the two real phases plus separate listing adjudication, not a fresh single batch or whole suite. An intervening manifest-schema setup failure before launch remains separate immutable runtime2 evidence, not semantic RED.

INT reauthenticated all5062 private frozen tracked paths, all538 dependency output hashes/sizes and actual f077 executable before continuation. The private compiler catalog has358 entries. Compared with current canonical source, exactly five differ: the four F362 lower/Native/Field prototype files plus the older private regression_test.rs. Only F371 Native source/test hunks were adopted, not its regression integration file. This lib-only evidence does not qualify that unexecuted integration binary or pretend the private export is a formal current Base. Original4a9 provenance remains unchanged.

Both sealed packets are preserved in new immutable custody folders. Original-pair outer516manifestcbb4fb24 and runtime3outer106manifest1b89e920 have all hashes, sizes, modes and mtimes independently checked by INT. All Source/Cargo/runtime/target holds ended. A fresh actual nonauthor must audit the necessary pair before any inventory Source phase. R1 raw consumer effects, N1 actual Native note route, physical inventory versus paid publication join, sufficient model/package/frame/role eligibility, historical202/native0/1/20sameArc/factory0, fullcontract/API/mutants/HLD/strict/formal/final gates remain pending. Story stays draft and unclaimed.


## Actual clean necessary-pair independent review

Actual independent nonauthor /root/contract_362_fresh reports0defects0smells0nitpicks for the bounded Native/Field pair in .claude/reviews/F-X362-necessary-native-pair-contract-pass-1.md, SHAeb0eab32. INT fully read the report and independently reauthenticated all10758 frozen input hashes. The author clarified only one artifact-access sentence: archived binary bytes were read for authentication, no executable was run and no target output was modified. This is an editorial correction, not another audit pass. Review ownership ended and no confirmation pass is required.

Consume this clean bounded result for the actual pair025e6650/3057acc0 with unchanged lower817f5c88/text956b. It grants no sufficient inventory predicate or full F362 approval. A separate R1 actual raw-consumer diagnostic may proceed only under a named tests-only Source slot. Its G/P setup must now use the actual joint reader once and retain its real model/token as metadata, explicitly distinguishing that from the old legacy setup. D remains actual direct original Source without document read, token or preparation. This changes no allowance, error, expected bytes, Source role or paid writer. N1 actual Native note path, publication byte join, historical202/factory0 and all fullcontract/formal/final gates remain pending.


## R1 actual-caller correction before Source

Before any R1 Source mutation, the author and INT reread actual template.rs2606-2607/2656-2670. The earlier readiness/grant incorrectly sent replacement to original rather than the actual discovered Source. INT adopts original-to-discovered-to-rendered, retaining the real returned discovery Source through lookup and second call. New unexecuted F1/F2 fixtures use real {{value}} spelling, with independent expected bytes/ranges and VALUEtail/VALUE results. All four old TOKEN controls stay exact and F0 stays byte-exact202. F0 has no operands, so its lower diagnostic terminates after empty discovery without a synthetic lookup or second nonmatching replacement. Native retention/publication join is not executed by that lower terminal.

INT fully read caller-adoptionHANDOVERbbc50e96/ADOPTIONa4c0930c and authenticated3membersa31b6bd9. This is an author/INT setup correction, not a shipping finding, executed expectation repin or new intake. Old recipe/reconciliation remain immutable. After F353 returned its temporary relocation Source slot, INT explicitly regranted the R1 lower document/text tests/inert-cfg Source phase with these corrections. Source preparation is active, no Cargo/runtime grant exists yet. Real incoming-record, Original-budget, roles and first errors remain separately observed at their actual boundaries. No Source role, allowance, API or inventory reuse is inferred.


## Actual R1 diagnostic outcomes and effect classification

INT fully read R1runtimeHANDOVERcc4fac6d and authenticated134members2b2198dd, all24actual identity/source/output/wait receipts,23unique rows/traces and fresh:falsebb77f06b/profileopt1debug2/assertionsoverflow/56dependency outputs. Check/build0, ten functions0 and baseline101. All23 rows ran:9 actual consumer successes,22 diagnostic expectation passes. F1 normalized VML reaches its paid factory and qualified carrier, then actually refuses Text selection during empty discovery. Lookup/replacement remain unreached. Old four controls and actual purity pass. No baseline expectation or Source was repaired.

INT fully read classificationHANDOVER02336403/ANALYSISdbde7340 and authenticated9members6c1140d5. F1G returns682 entirely generated bytes, no usable original/word/events, no Text.select and allowance/copied0/0 before refusal. This is absent selected work, not exhaustion. G's actual requested reserve byte count was not recorded. P/D retain386 physical bytes and real token/tail intervals, select9+4 gives1612 and discovery/replacement copy4then8 without renewal. NotesG has the same failure already present without notes. The Run.extra_xml transport explanation remains a source-supported hypothesis until the returned-owner facts are observed, not a canonical Native defect.

F2 all routes succeed but G has no Original facts/incomingfalse and allowance620, while P/D admit actual OriginalKey part0[121,196), current21/incomingtrue, later reuse its facts with incomingfalse and allowance3299. Both emit71. Actual arithmetic is620=5*124 versus3299=75+(21+5)*124. No field_publication_bytes branch hook entered, so none is inferred. F0 lower actual202/498/PAGE current9/raw67/prepared frozen0 remains distinct from absence of a Field and from Native factory0 acceptance. Foreign/sticky/exclusion first-error paths differ by reached real caller.

These results disprove generic physical substitution from the necessary pair alone. No fieldless shortcut, role grant, Source remint, paid writer change or sufficient predicate is approved. A separate read-only actual Native N1/publication-join recipe is now requested, including a real public VML split-text repro and exact SourceArc/factory/current-model/frame/package caller inputs. Lower source_notes and standalone constructors do not supply those Native gates. Full eligibility/hard202/factory0, formal and final debt remains.


## Native N1 and scalar publication observation phase

INT fully read readinessHANDOVERe3d21d3a/RECIPE23806211 and authenticated3members706ca599. Actual Native note inventory first validates and serializes main, resolves relationships, then takes related Source, reads notes and puts it back only on success. Ambiguity may follow retained read facts, and a failed read after take may leave the entry removed. These partial effects remain observable. Main scalar publication first compares a paid current-model source against inventoried bytes. PAGE202 empty operands never reach that comparison. Neither lower R1 nor pair-current establishes these Native effects.

Separate author331 now has Source-only authorization for Native document.rs and template.rs tests and inert cfg observations on the existing private362tree. Lowera0b8/3a69 and Field3057 remain exact. Six proposed functions declare28 fresh rows covering historical hard202 extra0/1/20, checked/opaque/custom VML dispatch, public notes, N1 interleavings and two existing-note wrappers. Six existing pair controls remain unchanged. Exact selectors and final row counts must be sealed before Cargo. No current result or Cargo/target authorization exists.

Count actual factory attempts and successful results at both existing document_source producer expressions, distinguishing raw inventory, scalar comparison and serialization fallback. Evaluate each producer once at its original position and preserve error conversion. Observation may retain already computed primitives or borrowed ranges only. No extra serialize, equality, parser, preparation, weak upgrade, held-lock relock, lower cfg export, feature or RUSTFLAGS bridge. Whole-owned-edit removal must restore Native025e6650/templatefe5af81c and all old tests.

Historical hard202 desired physical Arc/factory0 is unimplemented and must qualify actual returned model/source/frame/records first. Count setup calls separately and keep cold inventory free of hidden inventory warmup. Standard checked textboxes cannot stand in for raw unowned discovery. Existing opaque construction needs actual parser/owner admission and raw branch evidence. Formatter raw refusal and unsupported grammar2 remain negative controls. Actual footnote/endnote public rendering, refresh and imported allocation must use Native relationships and real take/read/put, not isolated source_notes. No current-model certificate, hit, predicate, writer bypass, role, quota, cache or comparison behavior is changed or approved. All formal, full contract and final gates remain pending. Sole plan stays draft.


## Actual Native N1 and scalar publication batch

INT fully read failed runtime1HANDOVERe83ca673 and authenticated32members0d4b740d plus both actual process/source/output/wait receipts. Check0/build101 is E0596 in the new ambiguity fixture, with no executable, listing or runtime credit. Separate setup2 changes only that test push through Arc::make_mut, exact inverse to Nativeedc9. All10members744219fa and current5062/358 inputs independently authenticated. No production or expected assertion changed. Failed evidence stays immutable.

INT fully read runtime2HANDOVER21f98c96/OBSERVATIONSd5f6a867 and authenticated337members64698f63, all56actual launch/PS/getpgid/source/output/wait receipts,27positive memberships, current and archived2dc3e284/profile and538 actual compiler outputs. Check/build pass, six new functions exit101/101/101/101/0/0 and21 old controls pass. Controller0 records independent outcomes. INT independently parsed26raw aggregate JSON rows and matched classifier core fields and event counts. Two unchanged note-pipeline wrappers separately pass. These are18diagnostic passes and10failures across28rows, not18successful consumers.

H physical202 actual reader/model/frame/context/record premises qualify, then1/2/21 inventories return498-byte new Sources and call the paid factory1/2/21times. The hard SAMEArc assertion genuinely fails. The subsequent zero-factory assertion is not reached, while actual nonzero counters were printed first. Setup normalization remains explicit, with no cold or first-ingress acceptance.

Actual VML legacy/v1 raw discovery, lookup, replacement, true scalar comparison, install, scoped N1 and save/fresh Native reopen pass. Inventoried682/rendered678 uses two actual factories. Lower F1 refusal is therefore not reproduced by Native. Known-plus-opaque legacy/v1 also passes. VML formatter is raw and refuses checked original paragraph context, exposing a new test-premise mismatch. CUSTOM legacy/v1 reaches true scalar join/install/N1 then later normalized-work refusal. Its downstream owner remains unlocated. No physical substitution was tried or approved.

Combined public foot/endnote legacy/v1/formatter reaches scoped N1, both Source note reads/put and qualified owners, then correspondence refusal. Final count/output/callback/save assertions are unreached. Isolated baseline/family returns footnote2/endnote4 owner0, but has no actual joint main pair. Text refusal stays sticky while N1 returns those tuples. Foreign/missing/ambiguity preserve actual first errors. Ambiguity uses ordinary fallback after changed package Arc, not failed source_notes or successful-put ambiguity. Wordsticky fails its Field-free10000-repeat setup before N1. No added quota, extra repeats or unsupported route follows.

All execution holds ended. Next author331 has read-only source attribution for the two downstream refusals and finite actual Field-bearing sticky/paired-main interleaving readiness. Static candidates are not executed causes or new canonical shipping findings. No Source/hit/predicate/role/paid-writer/compare/API change is authorized. Full sufficient correspondence, hard202GREEN, first ingress, public note acceptance, API/formal/independent/mutant/strict and final riders remain pending. Sole plan stays draft.


## Post-N1 actual diagnostic boundaries and sufficient-domain limits

INT fully read postdiagnostic HANDOVERbcd9204d and authenticated491membersc8cde06b, including the two separately pinned nested historical source manifests. All25complete diagnostic JSON rows match raw stderr and19pass while6fail. All16actual child identity/source/output/wait chains qualify without timeout. Actual and archived06e89203 executable, opt1/debug2/assertions/overflow and538 reported compiler outputs authenticate. Seven function exits are101,101,0,0,0,0,0. The wrapper0 records collection completion, not allGREEN. Sourcefff376cb/template898fc968 stays frozen and all holds ended.

The new valid combined-note fixture uses actual public create_endnote and qualified final sectPr order. Legacy, v1 and formatter each return2, save and fresh Native reopen. The old malformed fixture retains its paragraph after final sectPr. Its actual post-N1 guard compares item1 PreservedNode to Paragraph, ranges456..621 and456..508. No guard or old assertion was relaxed. Both first-error causal rows observe unchanged held model/notes/identifier Arcs and package before later public held-location reads. This is bounded held-state evidence, not universal ledger atomicity.

CUSTOM legacy/v1 reaches successful post-N1 item0 composition and then actual repeat_source of134bytes refuses at frozen template.rs1764. Its lower role/reservation cause and canonical applicability remain unproved. VML formatter remains a false checked-positive premise. Actual Field-sticky N1 refuses even with pair allocation true and installation Some(Ok(true)). Notes-family N1 succeeds with Some(Ok(false)), and full caller-prefix N1 succeeds with allocation association false. Pair presence, token-current or N1 success is therefore not a sufficient eligibility certificate. All primitive declines remain explicit.

INT fully read sufficient-domain HANDOVER88415bc7/RECIPEaf7bfd77 and authenticated3members863e17f4 plus all10source/evidence pins. No sufficient predicate is constructible from current stored facts. Terminal-empty main raw discovery is only a proposed conservative domain. The actual raw walker selects Start txbxContent by local name, so absence of qualified Word owners is insufficient. Complete admission event coverage through opaque/foreign captures, exclusion of normalization-introduced candidates, actual already-satisfied Field effects and exact current Native model/frame/package/reader/error correspondence remain missing. No additional scan, early preparation, role, allowance, source remint, physical substitution or paid writer bypass is adopted.

Hard physical202/SAMEreaderArc/factory0 remains genuine RED. Prepared H setup is not first ingress. The proposed canonical CUSTOM one-case applicability control remains unexecuted and needs separate authorization. Full N1 partial-effect paths, all A1-A12/B1-B4, API/resource/mutant/strict/independent/formal/final acceptance stay pending. This plan remains draft and unclaimed.


## Complete physical event seam, still no sufficient reuse

INT fully read reader-scope HANDOVER77e31c27/RECIPE78a03e9b and authenticated3members6652dfd1 plus all8source/provenance pins. Source inspection confirms plan_capture_with_context's already-required event loop reads through EOF without subtree reader advancement. Ordinary and named-reader admission already call it. A private success-only optional Start-local-txbxContent observation can therefore be investigated without another scan, parser hook or module. Typed document/body readers are unsuitable because delegated captures skip descendants in the outer reader.

This seam is not a sufficient inventory predicate. Scalar instruction/result escaping is closed only for the identified scalar writer branches. General raw, ordered and typed Field cache introduction remains unproved, as do current Field effects, exact frame/package/model correspondence and error ordering. The next inert-candidate recipe is metadata only, with explicit changed-input invalidation, finite independently declared tests and fresh assessment before Source. No bit, hit, new API, normalization writer class or first-ingress acceptance is implemented or approved. Hard202/factory0 and all full contract/formal/final debt remain.


## Inert scope assessment and N1 caller inventory amendment

Actual independent nonauthor /root/contract_362_fresh reports0defects0smells1nitpick in F-X362-inert-reader-scope-design-pass-1.md, SHA0adbe9a2. INT fully read both parallel reports and independently reauthenticated all120003shared frozen input pins plus both report hashes. The unified review lease ended before remediation.

N1 corrects the bounded recipe's two-consumer wording. There are four direct production planner calls: prepare_part8632, plan_original_capture_records8925, admit_reader_source9314 and admit_actual_field_reader9410 in the frozen lower document.rs. Their complete observation describes only that exact input, possibly a fragment. The direct qualifier5233 is separately incomplete and initializes None. No bit is a whole-document installation certificate.

INT created a distinct immutable readiness2 caller-paragraph correction with exact inverse, unchanged33row catalog and unchanged8source pins. No Source or semantic proposal changed. The original candidate and report remain immutable. Actual pass2 must close N1 to reach the user's required0defects0smells0nitpicks before an inert Source phase. No implementation, sufficient inventory predicate, normalization theorem or story approval follows.


## Clean N1 remediation assessment and inert Source stage

Actual independent nonauthor /root/contract_362_fresh reports0defects0smells0nitpicks in F-X362-inert-reader-scope-design-pass-2.md, SHA3a6575d9. N1 is closed against the changed caller paragraph. INT fully read the actual report and independently reauthenticated all114550frozen input pins plus its hash. The review lease ended. No unchanged clean-pass confirmation or semantic execution occurred.

The corrected candidate may now enter a separately scoped inert Source phase. Author331 must first seal its unrelated F353 read-only metadata, then change only existing lower document.rs with the optional complete-event observation and one33row aggregate. Existing tests and every other source remain exact. No duplicate read record, getter, API, hit, normalization class, Field preparation, role, work or allowance change is authorized. Source must freeze and return with its exact whole inverse before a separate Cargo decision. The actual bit remains pending Source and execution, not a sufficient reuse certificate. Full hard202/factory0, first ingress and every original contract/formal/final obligation persist.


## Inert scope Source checkpoint

INT fully read HANDOVERf5b196ab and complete SOURCE.patch, authenticated379membersaac537be plus current5062tracked/358compiler inputs. Seven small production hunks and one33row aggregate have an exact unique inverse to the ENTIREa0b8 source. Frozen lower document107f384a changes no other file. Nativefff376/template898f/text3a69/Field305 and all old tests remain exact. The earlier metadata files-object preflight failure is preserved from before any Source write, with no compiler or semantic credit.

The optional physical-event observation remains inert. No duplicate read record, getter, public API, hit, normalization class, Field registration/preparation, role, work or allowance changed. All33rows and actual-type layout remain unexecuted, with old allocation delta explicitly unmeasured. Source/Cargo/process/target ownership ended before sealing. Metadata-only preparation for a bounded lower controller is authorized, with3exact functions: new33, old/new reader model-side-effect equivalence and existing joint-source observation purity. No Native campaign repeats and no Cargo grant yet. Full sufficient correspondence and formal/final acceptance remain pending.


## Actual inert complete-event observation

INT fully read runtime HANDOVERdb40a194 and authenticated473members6851659e with modes, actual8inner plus1outer identity/source/output/wait0 chains, actual and archived67c2ce9d/profile and57reported compiler output paths. Current5062/358 and tools are exact. All3positive exact listings and3functions pass. No timeout, observer gap or lingering owned PID occurred. The earlier Native06e/538 target proof remains historical after this lower build, with its archive and source preserved.

INT independently matches every33raw JSON row and the actual layout line. All21literal admissions,8actual reader/installation distinctions and4coordinate/insertion controls reach their assertions and pass. Empty/comment/PI/CData/escaped/BOM/declaration cases remain complete absence, while all declared Start-local foreign/alias/shadow/opaque/control/MC/VML/DML/nested and split-UTF8 cases observe presence. Constructor scope persists separately from second/legacy/notes-family installation replacement. Failed paragraph read returns its actual qualified-root error while the prior identity stays current, and foreign Source errors first.

Actual ConstructorFailures size208/align8 and Optionbool size1 are host/artifact-specific. Old size/delta stays unmeasured, with no padding or allocation inference. The two unchanged old functions separately pass model/side-effect equivalence and original joint-source snapshot purity. The old snapshot deliberately does not expose the new primitive. A02 is not hard202, and no Native H/factory0 or inventory test ran.

All holds ended. Source107f remains frozen and the bit has no consumer. Fresh nonauthor implementation assessment remains due. Normalization introduction, Field readiness/effects, Native model/frame/package/error correspondence and every original fullcontract/API/formal/final obligation are still unresolved. Scope absence is not reuse permission.


## Clean independent inert implementation assessment

Actual Source nonauthor /root/contract_362_fresh reports0defects0smells0nitpicks in F-X362-inert-reader-scope-implementation-pass-1.md, SHAc061b17d. INT fully read the report and independently reauthenticated all151966shared pins and both report hashes after the two actual reviews. The unified lease ended. No clean confirmation is required.

The exact eight-edit inverse, unchanged other sources, complete event observation and insertion invalidation, all33raw rows and actual process/artifact evidence are independently assessed. The primitive remains inert and no A1-A12/B1-B4 criterion is completed. Next is concrete sufficient-domain and Native correspondence design, with normalization introduction, actual Field effects and model/frame/package/error joins still unresolved. Hard202/SAMEreaderArc/factory0, first ingress and all formal/final obligations remain pending.


## Concrete terminal-domain limits and next inert candidate

INT fully read terminal readiness2 HANDOVER8bbe80c2/RECIPE4751077a/CATALOG and authenticated4members20103bbd,7source/9reference pins and all358current compiler inputs. Its15invalidation categories and18cases are unexecuted. Actual model Weak association through the private Arc mutation gateway is useful, but does not certify external Native frame/package/operation state. Current scope absence remains insufficient.

Desired scalar replay class includes the actual PAGE branch only if its real ordered/typed/raw writer behavior is proved. Existing Empty false stays exact and normalization introduction remains independent. Actual Field registration, selected origins, memberships/roles and old writer/admission errors still need effect equivalence. No early preparation or numeric debit guess can manufacture readiness. First ingress, hard202/SAMEreaderArc/factory0 and all original obligations remain unqualified.

Adopt next tests/inert-observation direction only. Author331 has metadata-only readiness for exact lower and Native observer seams and two existing-module aggregates. No production fact/class/getter, predicate, hit, public API, Source or Cargo grant follows. Lower cfgtest diagnostics cannot be imported by Native dependencies. Observer purity, actual first-error snapshots and independently reached same-once branches require a different actual assessment before Source. Earlier undefined-variable metadata failure is preserved as setup only.

## Clean independent terminal-observation Source assessment

Actual nonauthor /root/contract_ctx_terminal report232f621bdc058144da450f441363fb9a12d786b3633a6eb4c67167b42a60e916 is0defects/0smells/0nitpicks in the Source-only instrumentation. Root fully read both wave reports and independently authenticated all16408files/891094898bytes plus exact reports at570b2265, then ended the freeze. Four current981770b5/1ce24a3a/5b8bb117/3f829d03 invert whole to107f/3a69/fff376/898f,27owned edits and1583old test bodies remain exact.12new rows/all18criteria retained. No Cargo, listing, runtime, type/privacy/borrow or fixture-admission qualification exists. No class, hit, free factory, early preparation, role, credit or sufficient normalization/current-binding proof follows. Current Source stays frozen and requires separately prepared/authenticated/granted sequential lower/Native execution. All hard202/SAMEreaderArc/factory0, first-ingress, full contract/A-ID/provider/resource/mutant/strict/formal/final debt remains. Status stays draft.


## INT bounded canonical first-public applicability

The sole plan remains draft. Adopt only the necessary current-source discriminator proposed in frozen readiness32b50ed9502b5e5e9fc7cdef06ec48491f0e83501878d3764a14f3c139c2adb0, actually assessed by independent Source-nonauthor /root/review_f362_canonical in report2a776e3b662f696a1c51f4f55ebd145a48965c2356c394536a658126874b316f,0defects/0smells/0nitpicks. Root fully read both and reauthenticated all394packet/input checks after review. The freeze ended before this amendment. Current358compiler inputs match the readiness at629d7a75. This metadata amendment adds no product API, provider approval or LOCAL completion.

A new durable private export of exact current canonical source may prepare ONE existing Native document.rs test, document::tests::f362_current_canonical_no_tag_page_first_ingress, plus bounded inert cfg(test) observations in that SAME existing file. Do not edit template.rs, lower source, other old test bodies or any other compiler input. Preserve all original calls and error/lock/drop order, evaluate each observed producer once, record only existing primitive stage/result/length and same-live-reference comparisons, and disable before allocating or observing when the gate is off. No extra reader/writer/serializer/preparation, lower cfg export, lock reacquisition, public getter, pair API or role/credit/class/predicate change.

Use the exact independent202-byte PAGE/cached7 input and the existing fx365_bytes_for_xml builder. Qualify input through a separate premise document. Two fresh rendering documents run C0disabled and C1enabled observations, each with the same held caller-state setup and first public render_template_versioned(Null,1). No diagnostic preparation, inventory warmup, changed model or public cache-prime read on either rendering document. Record actual first Results and held model/notes/identifier/package outcomes before later public reads. Compare exact C0/C1 outcomes and purity, then retain desired count0 as a real assertion. An actual refusal stays a failure, not an expected-success repin.

Current canonical has no private joint identity API or Native reader pair. Keep absent installation/role/eligibility facts unknown. The matching normalized-work message has13sites in12whole identical functions, so it cannot identify the leaf or numerical debit. Source41 has no borrowed Program/Item carrier repair. No copied private aggregate or hidden API port is permitted in this discriminator. F350 owns full simple PAGE acceptance through F346, and no reverse completion dependency is added. Any actual source/gate conflict needs explicit same-plan reconciliation.

Use a separate durable working tree outside its frozen evidence packet, pin the actual current source and metadata Base, and keep all old tests exact. Whole owned-edit removal must recover the ENTIRE canonical document.rs and all357other compiler inputs. Freeze and return Source with two exact schedules before separate controller/type/runtime authorization. Future /private/tmp/rdocx-s961-f362-canonical-restart1-target is exclusive to that NEW physical tree and remains absent until its grant. This case does not replace any original A11/B1/B4,18criteria, hard202/SAMEreaderArc/factory0, full provider LOCAL/mutant/scoped-review or final obligation. No status, dependency, ledger, baseline, push, tag or delivery follows.


## INT combined canonical diagnostic scope

The full F362 plan remains draft. This proposed bounded diagnostic amendment
supersedes only the earlier SAME-Native-file observation restriction after
actual Source2 session92861 retained the same first public Err in C0/C1. Its
six main preparation calls all returned Ok1, so those calls do not locate the
failure or prove the enclosing inventory returned. No sufficient reuse,
installation, lower leaf, hard202/factory0 or provider completion follows.

Select the narrower readiness5/6 mechanism, not the earlier106expression
proposal. The finite authoritative catalog is
`.claude/scratch/S96.1-restart-20261116-1/F362-canonical-readiness6/STAGE-CATALOG.json`,
SHA256 `eada0bce32df9a40ba271db62faa983fb132bfd67bab931ba0657a9c08f75fe7`.
Its RULES.md SHA256 is
`be2b439235031c7cbff66b554d9bdc474f06ef668d284a0b403b1c566b5fd9bf`,
and packet manifest is
`aa8b8ff18adf35bad15eb8ce4cb97d30a253f0218b178672adeada9facb69162`.
Read both completely. They define85sites/147new static literals, eight actual
inventory Result observations ONLY, lexical family/subphase cutsets,14existing
refusal points and six actual replay caller closing points. The18diagnostic
families are not the18feature acceptance criteria. Bootstrap is outside that
family set. No arbitrary dynamic event count or lower-leaf guarantee is added.

A later separately granted Source phase may change ONLY existing Native
document.rs and template.rs in a new durable private export. Existing
Source2 observations and exact C0/C1 body stay unchanged. The two existing
Native enabled/note helper signatures gain cfg(test)-only pub(crate)
visibility, with their bodies and one tape exact. No public shipping API,
new observer registry/context/guard/wrapper/TLS state, module, test function,
fixture, dependency, generic or trait is selected. All755document test bodies,
all old template bodies and every other compiler input must remain exact.

Every new hook checks the existing enabled gate before extra work and records
only the existing primitive schema. Aside from the eight borrowed inventory
Result.is_ok observations and inventory.return's existing roots.len, new
ok/value/flag fields are null. Each actual old call, argument, condition and
error expression stays once at its original position. Do not hoist conditional
inventories or add a lexical wrapper around old statements. Marker success
follows complete old statements and required putback/invalidation/drop work.
Selected-source and consumed-self tail returns keep their original expressions
and close only at their declared existing caller success. Lazy refusal hooks
stay inside their original error-construction arms, without rereading predicates.
Actual Source assessment must prove temporary/borrow/drop/lock and first-error
order, not infer it from this metadata. Unpreservable seams return for explicit
reconciliation rather than expanding the framework.

Offline rules require complete provenance-bound C0/C1 rows, bounded observer
purity, original first Results/held4 before later public reads and a valid
finite transition sequence. Actual propagated Err may seal active intervals
as FAILED, never success. Keep saved failure paths after closing child frames.
Unmodeled fallback, inconsistent ordering, missing/persistence/observer facts,
ambiguous active families or malformed closures yield UNKNOWN or the bounded
candidate set. Branch absence is not proved merely by absent success markers.
The output locates at most a reached failing family/subphase or existing
refusal point. Lower debit, installation and sufficient correspondence stay
UNKNOWN/UNPROVED. No producer, reader, serializer, getter, preparation, model
snapshot, Source role, quota, allowance, credit or eligibility change is granted.

Fresh export preparation must pin the actual canonical Base and dirty metadata,
current compiler inputs and instruction/plan revision. Reapply only the exact
previously assessed Source2 diagnostic edits when needed to obtain its unchanged
observation baseline. Pin that intermediate full beforeimage, then uniquely
invert only the new changes back to it. Whole removal must also recover the
current canonical compiler files, with any changed relevant source reconciled
before continuing. Do not assume old path counts or substitute stale metadata.
Freeze exact Source/catalog/old bodies and return for different-author Source
assessment before any controller/type/runtime decision.

Future working export, evidence and target are distinct literals:
F362-canonical-work-restart3, F362-canonical-source-restart3 and
/private/tmp/rdocx-s961-f362-canonical-restart3-target. Source2 target was
actually retired after full5879member custody authentication, manifest
`a31131fcc2ecf26a5eddb9a567908e140e2b394f1596b5a0dbba537e14802f7d`.
Its archives/current-witness records are historical. Never assume those target
paths live, share a target across trees or recreate old current proof.

The future ceiling remains one check, conditional existing-lib no-run build,
positive exact list and the same first-public C0/C1 test. Desired Ok0 remains
a real assertion. Setup/observer failure or refusal stays failure, not a
relabelled pass. Separately reviewed/authenticated controller and explicit
compiler/target grant remain required after the Source assessment. All
original A1-A12/B1-B4,18criteria, hardphysical202/SAMEreaderArc/factory0,
borrowed Program/Item repair, formal dependencies, genuine LOCAL, scoped/HLD/
microscope, installed/native/Word/hash49/CI/SemVer/F286/final gates remain due.

This direction still requires actual different-author bounded contract
assessment before a Source grant. It does not approve the full feature,
change status, unblock a provider or authorize Source/runtime work by itself.

INT adopts this bounded diagnostic scope after the actual independent
combined diagnostic contract pass1 returned0defects/0smells/0nitpicks. Its
review SHA256 is
`e39f63176c49981beb7d6827318cf7faf6d1952133d0e88f513fbfff1af798f9`.
Root authenticated all five packet members,29input pins and85source excerpts
with156checks and0failures. The frozen preparation plan pin56912291 is the
historical HEAD before this amendment, not a claim about the amended live plan.
The finite diagnostic direction is adopted. The full feature remains draft,
and Source preparation still requires a distinct explicit grant followed by
actual different-author Source assessment before controller/runtime authority.

INT clarifies the eight granted Result bindings as expression-only blocks at
the original call positions. Each block may contain its enabled before hook,
the once-called inventory Result binding, enabled borrowed is_ok observation
and that same moved Result. The original outer question-mark, chained consumer
and short-circuit/conditional position remain exact. No old statement is wrapped
or optional call hoisted. This supplies no advance temporary/borrow/drop proof.
Source3 must retain all eight original statement and before/after expression
spans for actual independent assessment and return any unpreservable seam.


## Diagnostic production closure amendment, Q-S961-INT-131

Actual independent F362 combined Source pass1 D1 reports that native.publish.tail precedes native.produce.after in the unexecuted Source3 export. INT adopts the same-owner diagnostic correction: close the production interval before the Native tail marker, then retain the unchanged immediate installation tail call. Preserve original compose/repeat/finish, installation and first-error order. Do not weaken the offline protocol or infer a product failure. Preserve Source3 and require a distinct frozen successor, full inverses and fresh independent Source assessment before compiler authority. Full F362 remains draft with all original gates pending.

## Diagnostic replay closure amendment, Q-S961-INT-132

Actual independent F362 combined Source pass1 D2 reports that expanded.publish.before precedes replay.final.after in the unexecuted Source3 export, crossing sibling intervals. INT adopts the same-owner diagnostic correction: close final replay and its own pending selected-tail before opening expanded publication. Preserve the original replay call, outer question-mark and publication statements. Do not relax stack matching or fabricate a successful event stream. Preserve Source3 and require the distinct frozen successor and fresh independent Source assessment. No runtime, provider or feature acceptance follows.


## Historical Source4 diagnostic provenance after F348 integration

F348 integration5e05f870 changes the canonical Field hyperlink helper and its two consumers, with four new tests and whitespace-only test formatting. Source4 was frozen earlier from the historical canonical39c0 snapshot plus the already assessed Source2 and bounded diagnostic observations. It is not the current whole canonical composition after F348. The existing selector name containing current_canonical remains its unchanged literal and supplies no current-HEAD authority.

For bounded triage only, INT selects that exact frozen historical Source4, without importing or reverting F348, altering fixtures or pretending a new whole-canonical run occurred. This explicitly narrows the earlier fresh-canonical diagnostic direction at this later boundary. Actual Source4 catalog, full source, input/plan acknowledgments, two independent Source assessments and all old tests remain required. Source4's scalar PAGE schedule stays exact. No absence-of-effect claim about the newly integrated Field change substitutes for execution provenance.

A separately reviewed controller may prepare the same check, conditional existing-lib build, exact list and unchanged C0/C1 diagnostic case against historical Source4 only. Actual execution still needs Root authentication and a precise historical-scope target/runtime grant. Results can support only triage of that frozen composition. They provide no current-canonical, formal provider, LOCAL, sufficient correspondence, installation, eligibility, performance or final acceptance credit. First Err remains failure and UNKNOWN rules remain strict. Product repair and normal formal claim must repin the then-current integrated sprint source and satisfy all original acceptance and final gates. The full feature remains draft and unclaimed.


## Diagnostic staging protocol amendment, Q-S961-INT-134

Actual independent historical F362 controller pass1 reports1defect/0smells/0nitpicks in the unexecuted classifier: successful final.reopen can bypass its mandatory staging envelope, and an already selected consumed-self return can admit unrelated new work before caller closure. INT adopts the coherent same-owner state-machine repair. Require actual staging entry, completed preparation and exactly one forced/normal branch before successful final.reopen closes. After branch selection admit only its declared caller closure or legitimate failure propagation, with unrelated installation/work yielding UNKNOWN. Do not weaken the protocol, edit Source4 or relabel the fixed historical Err. Preserve controller5 and require separately frozen successor, fresh independent assessment and actual discriminating C13/C14/C15 controls alongside all other declared controls before a runtime grant. Full F362 stays draft and historical-only triage supplies no current-canonical/provider/final credit.


## Diagnostic component input binding amendment, Q-S961-INT-145

Actual independent F362 controller6 component-controls pass1 reports1defect/0smells/0nitpicks: the unexecuted harness authenticates its manifest but consumes an unbound INPUT-PINS file, allowing a matching changed pin/fixture pair to evade the intended packet identity. INT adopts the same-owner harness correction. Authenticate the consumed pins against the grant-bound manifest, bind every consumed classifier/catalog/protocol/fixture and parse or execute those same verified bytes. Keep valid failure-receipt authority separate from component admission. Preserve proposal1 and add a discriminating metadata-drift control that keeps the original manifest, changes the pin/fixture pair and rejects before classifier execution. Require a separately frozen successor, fresh independent assessment, Root authentication and a distinct exact execution grant. No actual drift/control result or Source/runtime authority is inferred. Historical Source4 and full F362 remain unqualified, draft and unclaimed with all original gates pending.


## Diagnostic custody control amendment, Q-S961-INT-147

Actual independent F362 current-stage/archive controls pass1 reports1defect/0smells/0nitpicks: proposed compiler controls do not compare complete witness maps, and the copy-fault matrix claims successful copy checks that its branch skips. INT adopts the same-owner harness correction. Preserve initial complete current/archive snapshots and assert exact expected membership and full rows after every case, including missing outputs and failed copies. Unreported live drift must not replace its original current witness. Copy-fault expectations must retain original maps and distinguish an attempted copy from a completed archive. Check prior archive metadata and executable mode as well as bytes. Add discriminating memory-only adoption/deletion sensitivity against these checks without changing controller source. Preserve proposal1, freeze a successor and require fresh independent assessment, Root authentication and an exact control grant. No actual controller custody defect, executed control or Source/runtime/provider/final acceptance is inferred. Full F362 remains draft and unclaimed with all original gates pending.


## Diagnostic AST toolchain amendment, Q-S961-INT-149

Actual separately authorized F362 stage/archive controls2 returned1 at the first S00 AST digest assertion, before any selected function executed. Metadata-only diagnosis proves all nine exact source hashes and recursive AST field models agree. The author-map hashes match Python3.14 default dumps, which omit empty fields, while pinned Python3.12 default dumps include them. Explicit Python3.14 show_empty=True reproduces the Python3.12 dumps. INT adopts the same-owner toolchain correction. Preserve the failed attempt and original maps. In a fresh successor generate and verify the runtime-consumed map with exact pinned Python3.12.13, record interpreter identity and dump options, and require that actual runtime toolchain. Keep exact source and AST checks, consumed-byte authority, all18 literal case expectations and three custody sensitivities. Do not skip or normalize away the guard. Require fresh independent assessment and exact controls authority before any rerun. No custody/control case, Source diagnostic, product defect or provider/final acceptance is inferred from the setup failure. Full F362 remains draft and unclaimed.


## Replay storage prerequisite, Q175

F-X393 separately owns the newly observed Native raw/source replay duplication, following actual Source5 final copy.repeat interval narrowing. Its current-canonical contract and implementation must land before the full F362 LOCAL provider gate. This plan retains original inventory Program/Item borrowing and all18criteria, hard202/SAMEreaderArc/factory0, identity/role/resource/error and final obligations. No inventory-only sufficiency claim remains. The completed Source5 diagnostic was bound to prior plancc4b79c5, retained exactly in F362-canonical-source-restart5/REFERENCE-CURRENT-SOLE-PLAN.md. That runtime remains historical phase evidence. Its old live-plan guards must not be rerun against this amended draft. Lower counters/call Result remain unobserved, no actual product repair or design approval follows.


## Current PAGE evidence and numeric diagnostic preparation, 2026-11-21

Root read and adopts independent ordinary-current-runtime-pass-1 with zero defects, zero smells and zero nitpicks. Current literal HEAD plus the assessed diagnostic overlays and current F348 Field source passes its scoped check and own LIB compilation. The exact PAGE body runs one test and fails its desired success assertion. Both fresh physical202 rows return the same normalized-work error, with all four held-state checks true. This is current failed desired behavior, with lower numeric guard and current installation still unknown. It supplies no PAGE success, provider completion or full F362 gate.

Select separate scratch preparation of failure-only numeric diagnostics at the three existing direct repeat/reservation candidates identified in the sealed normal-failure-site facts. Preserve exact guards, original Result/error priority, success assignments and original lock/local drop order. Numeric output may occur only after the original ledger guard has dropped, through best-effort debug-only writes with no payload content, new API, observer gate, additional ledger query, input, role or allowance. Correlation to C0/C1 remains unassigned unless actual separately assessed source and receipts prove it. No live source or execution is selected until independent source assessment is clean. F393 remains unfinished and no causal attribution is inferred.


## Numeric diagnostic actual qualification selected, 2026-11-21

Root read and adopts independent numeric-failure-source-pass-1 with zero defects, zero smells and zero nitpicks. After actual F355 Candidate body completion, select only the assessed two lower diagnostic afterimages in the existing exclusive current F362 source/target. Authenticate complete before and prepared5567 inputs and current Native/Field composition. Compile its own Native LIB with debug assertions, discover the unchanged PAGE selector and run its actual body. Preserve desired Ok0 and every original error and held-state check. Numeric output does not make a failing PAGE test pass. Keep lower records unassigned to C0/C1 unless actual receipts separately justify association. No new source fact, input, role, allowance, behavioral repair, provider cause or full F362/formal/final gate follows. Independent actual runtime assessment remains required.


## Actual numeric copy failure adopted, 2026-11-21

Root read and adopts independent numeric-failure-runtime-pass-1 with zero defects, zero smells and zero nitpicks. The actual unchanged PAGE test still fails desired success, with both held-state rows intact. Two actual site3 records identify the aggregate publication-copy guard with emitted1206, computed allowance1250, requested67, added0 and computed constructor allowance1250. Arithmetic gives44 remaining and23 excess. These records remain unassigned to individual C0/C1 rows and do not establish provider causation, current installation or input eligibility. No expected result, allowance or production repair changes. F393 remains unfinished, with its approved contract and the global design barrier intact.


## Existing Arc component finite PAGE composition, 2026-11-21

Root fully read and adopts independent Arc-staging-composition runtime pass1 with zero defects, zero smells and zero nitpicks. Preserve actual21-member runtime97d77330bdc7b6038c5ff4e4f62cd4adc8fae035d2e0baa52cad32c1c6e98b13 and reviewed15-member sourcea8aed3b9. The existing F355 Arc staging assignment alone was composed over the numeric diagnostic source, with all other5566 inputs exact. Ordinary compile1e1947 and catalogueb6a002 exit0, zero diagnostics and exact selector once. Own saved Native131c6280 runs body57c566101, one failure/1309filtered, at the unchanged desired Ok0 assertion. Both physical202 C0/C1 rows and entire tapes0/178 are exactly equal to the numeric predecessor, including original normalized preflight-work Err and held4true. All5567 source bytes, modes and membership authenticate afterward.

Two lower site3 records remain unassigned to the individual rows: emitted1206, computed allowance1250, request67, added0 and constructor1250. Remaining44 and excess23 are arithmetic only. This exact component alone did not change this schedule's result. No universal Arc irrelevance, F393 cause, Field eligibility, initial installation, sufficient guarded-current reuse, hard202/factory0 or PAGE repair follows. Preserve the original expectation and failure histories, with no new story for the continuing registered refusal. Current private source stays6260246c and is not silently restored. Rust lane is idle. Global draft barrier and F355/F393/F362 LOCAL, full criteria, HLD, independent microscope and all final gates remain binding.


## Cold-pair factual reduction assessed, 2026-11-21

Root fully read cold-pair-terminal-domain contract98d7b4fbd95372715ca15101165063ebaa14b99e283231f3bd76d89b00f35a2a and its independent pass1 with zero defects, zero smells and zero nitpicks. Accept the bounded factual reduction only: initial flush already retains physical202, an actual joint operation read/current Native model association is necessary, and the proposed whole physical EOF observation must match actual Start local txbxContent consumers. PAGE can have an OrderedFieldResult. These facts supply no sufficient guarded reuse predicate or new public API approval.

Actual preparation order/effects, frozen versus from-read Field identity, current-input union, same actual model Arc, full terminal normalization closure, discovery/map/old-error preflight, invalidation and new costs remain unresolved. The sealed actual PAGE failure and hard202/SAMEreaderArc/factory0 criteria remain exact, with all18criteria and F355/F393 dependencies. No Source grant or formal status change. A separate read-only preparation-order supplement may reduce the remaining concrete seam.


## Preparation-order feasibility assessed, 2026-11-21

Root fully read preparation-order-effects three-member1feb8b34130b9fe63ce631b00dd6c1afa16e240439b2cbcbae250d7df876988a and independent pass1 with zero findings. Accept its bounded factual matrix. A complete successful first programs call and actual callback boundary precede a proposed new read. Frozen and from-read preparations have distinct real membership/registration/effects, and equal returned Fields do not undo paid cloning or receipts. Actual mutable main-body access crosses DocumentModel::deref_mut before the changed flag, so changed=false cannot preserve a retained second model Arc by itself.

Moving one owned returned model into the candidate and taking a handle later is structurally constructible, not an adopted remedy or semantic current-reader proof. Read/preparation first-error/partial-work equivalence, actual post-preparation model generation/ordered-state closure and real Original-versus-frozen input reconciliation remain three distinct closed gates. Late read additionally lacks producer-authenticated prepared-owner transfer. No actual differing-error pair, duplicate grant measurement, successful physical202/SAMEreaderArc/factory0/Ok0, sufficient reuse predicate, public API or Source grant follows. Preserve all18criteria and formal/final obligations.


## Governing finite PAGE continuity and early-read direction, reserved Q437/Q438

This append reconciles the still-draft contract. Q-S961-INT-437 and Q-S961-INT-438 are reserved proposed selections for Root adoption/registration after independent assessment, not already registered findings or an implementation grant. Status remains draft, formal feature remains pending and actual providers remain incomplete. Earlier unrestricted currentness, Native-only/no-lower-API and complete old-Native-error-priority wording is superseded only by the exact choices below. No historical packet or observed failure is rewritten.

The governing finite source is continuityfd242cb3123fcd1965b2ab6b73fcbd90ce71252d364621a4fc4ca2e495434132 and role-union4713562f359b62a1dc6a2707d6dffd65a82b49226d291879d59309d13971de48. Normal author recommendationd61ad5b44ffe39ceaa0a7539176496e6c6eba9a6eb1e98560f80fcd0d2a20132 consolidates Root's actual one-read/preparation result, not an independent review of its author's test. The exact PAGE202 class is FLAT Simple physical cache7 with simple_cached_runs and ordered_result=None. The earlier cold-pair sentence saying PAGE can have OrderedFieldResult does not describe this exact literal. General ordered-scalar support remains distinct and unqualified.

### Reserved Q437, explicit earlier joint-read error boundary

Preserve the actual initial ordinary model resource preflight, operation construction, WHOLE first successful template_programs_scoped and existing optional callback-location work in their original order. Only after those complete may the finite selected candidate perform ONE actual same-operation joint document read from that actual retained first-flush Source. No read is inserted before an already-reached old failure, and the callbackNone test does not waive the real formatter boundary.

The reached priority table is part of Q437. Citations are current canonical HEAD2e9, not lines shifted by the additive test. No row moves an already-reached old error behind the read.

| Actual invocation | Position relative to new read | Exact priority retained or selected |
| --- | --- | --- |
| template.rs:2691 validate_model_resource_limits, implemented at document.rs:27753 | BEFORE operation and first inventory | Main/notes/comments/glossary model resource checks and the initial actual Field preflight_current_field at document.rs:27778 still win. The new read cannot preempt them. |
| template.rs:2736 operation construction, :2757 WHOLE first inventory and :2759 actual callback-location branch | BEFORE new read | All reached operation, original part/source capture, flush/inventory and callback errors stay first, with their reached effects. |
| source_document body at lower document.rs:7641 and current-fact recording at lower text.rs:2770, shared by proposed joint reader | NEW read after the successful prior rows | Preserve this actual lower root's Source/refusal/map/admission/parser/current-fact error order and partial effects. Its reached Err may now stop the later rows. |
| document.rs:30845 preflight_current_field during prepare_current_field_models, then the actual lower from-read preparation at lower document.rs:6763 | AFTER new read | Only THIS later actual preparation invocation may be preempted, not the initial preflight already performed at :27778. Keep Field attachment/source-replacement/normalization checks and their actual order when reached. |
| document.rs:31179 ensure_referenced_hyperlink_style then :31182 preflight_flush_required_bundles, implemented at :32186 | AFTER Field preparation | Existing styles/numbering/notes bundle reservations and relationship-allocation checks stay in their old order if reached. Their later Err may be unvisited because the new read failed. This is not a blanket classification of every Native resource failure. |
| template_raw_sources_scoped at document.rs:54299, actual document_source at :11203, actual lower source_model_document/from_read resource checks at lower document.rs:6861/:6907 | AFTER preparation and second whole inventory on the raw-scan path | These later actual model-writer resource/registration/emission/admission failures can be unvisited on new read Err. They are not preflighted early, deleted or waived. |
| template.rs:2608 replace_original_template_literals, lower document.rs:7968 actual map/input construction then lower placeholder.rs:4094 exclusions and :4095 sticky check | LATER raw discovery | Existing map, exclusions, sticky, operand-conflict and actual copy effects keep their old order if reached. Q437 gives no terminal bypass or checker-based refusal suppression. |

The actual new joint-read/current-fact lower-root Result may now precede otherwise unvisited later invocation errors in that table after the successful first inventory/callback boundary. This is an explicit public Native error-order choice for that new read, not a universal promise that new errors wait for whole Native completion. Preserve each reached old-versus-old error ordering and actual partial effects inside the real lower reader and all subsequent old operations. No rollback of registry/work/read/publication/callback effects is invented.

The new reader shares the substantive existing document read/install body and preserves its actual old within-root guards, parser/current-fact errors and successful installation semantics. Preserve ordinary existing allocation failure and poisoning behavior. No recoverable atomic OOM policy, new error enum, synthetic Size, marker or metadata classifier is inferred from adding the opaque identity. Its real small installation allocation/control-block lifetime remains a measured/disclosed cost.

If the joint read returns Err, propagate that actual Result through the selected Native error conversion at that frontier. Do not catch unsupported/failed reads to resume frozen preparation, read again, retry another operation, manufacture a Source or grant, increase/reset allowance or use an extra paid factory as qualification warmup. After a successful read, required preparation is the ONE actual from-read path on the jointly returned graph and source. No earlier frozen preparation or prepared-owner transplantation precedes it. Missing preservation never yields shortcut authority, and no failed old Result is retried. Existing genuinely required paid producers keep their real work and errors when reached, with no extra call to manufacture eligibility.

A successful literal read/preparation result is finite positive evidence, not an error-equivalence proof for other inputs. Source qualification must include actual selected/new-read failure placement, reached effects and old earlier/callback/preparation controls. Do not manufacture an unobserved differing-error pair or reclassify a setup/compile failure as semantic RED. This selected boundary resolves the product error-order choice, while its real implementation/effect proof remains mandatory.

### Reserved Q438, complete selected proposed public surface

The following are the complete proposed public callables for the selected joint-read/current-installation and per-preparation handback direction. All three methods and BOTH opaque public types are currently UNAVAILABLE in canonical product source. Historical private metadata prototypes and clean bounded API reviews do not provide a current canonical provider. Existing source_document and prepare_template_field_from_read retain their signatures and behavior. These additions are public Rust surface despite doc-hidden, exported only through the existing rdocx_oxml::document module, with no crate-root re-export, Native facade or binding method.

```rust
#[doc(hidden)]
#[derive(Clone)]
pub struct ScopedDocumentReadIdentity { /* private */ }

#[doc(hidden)]
pub struct ScopedFieldReadPreservation { /* private */ }

impl ScopedWordOperation<'_> {
    pub fn source_document_with_read_identity(
        &mut self,
        source: &ScopedWordSource,
    ) -> Result<(CT_Document, ScopedDocumentReadIdentity)>;

    pub fn document_read_identity_is_current(
        &self,
        source: &ScopedWordSource,
        identity: &ScopedDocumentReadIdentity,
    ) -> Result<bool>;

    pub fn prepare_template_field_from_read_with_preservation(
        &mut self,
        current: &crate::text::Field,
        source: &ScopedWordSource,
        read: &ScopedDocumentReadIdentity,
        normalize: bool,
    ) -> Result<(crate::text::Field, Option<ScopedFieldReadPreservation>)>;
}
```

The identity retains the existing proposed private operation Weak and installation Arc, with Clone only. No public Default/Eq/constructor/getter or caller-minted identity is selected. Mint jointly with the exact successful document-read facts installation and return it beside THAT actual model. Legacy readers mint no unused identity. Another successful document read creates a new installation, and successful paragraph/notes/comments family replacement retires the current document installation. A failed read retains identity only if its exact associated facts installation actually survives, preserving all real old partial effects.

The checker preserves existing Source operation-membership errors first. For a valid Source, stale/missing/family-replaced/foreign-operation identity is false. It observes the actual current document-installation token under the existing facts synchronization and grants no role/work/allowance, restores no facts, clears no error and mints nothing. True proves only that installation at that observation. It is not a lock, semantic-current-model check or future-validity capability.

ScopedFieldReadPreservation has private fields and no public constructor, Default, Clone, Eq or authority getter selected. Its presence is the real called preparation's bounded semantic effect, consumed only at that synchronous Native visited owner. It cannot be attached to another Field/model/source by a later lookup. Native needs no private lower accessor or extra public checker: it joins the Some outcome from THIS call with THIS actual no-slot-install decision before ending those owner/custody borrows. The token is not a Source receipt, input, quota, grant or independently reusable writer permission.

The shared substantive preparer still performs existing check_source, refusal, actual read_facts/source-map checks, register_original_fields and real model-origin registration when normalize is selected, actual work lease, Field clone/receipt minting and actual normalization. Old Err remains Err. After successful old preparation it returns Some only for the genuine current one-owner flat scalar read class, actual parsed FieldSource association, required normalize path and observed no source/semantic/flag/pending/child/cache/ordered replacement. Unsupported class gets None without weakening that old Result. No second preparation, parallel AST/XML walk, display writer, Source factory or revised work formula supplies the effect.

Establish the finite class DURING the real constructor/admission/owner completion, not by a later classification scan. The bounded private data remains the prior one-owner read class, actual installation/source anchor, actual parsed FieldSource Weak and preparation state. It is not a per-Field history, TLS/global/latest-read registry, model Arc or address certificate. Weak storage retains its real control block and can be invalidated by actual COW/dissociation. Concrete sizes, capacities, costs, auto-traits and allocations must be qualified on actual current types, with no16byte stable-ABI or allocator-cap claim.

### Actual Native no-install and unique-owned custody join

Move the actual jointly returned CT_Document ONCE into the actual private candidate's DocumentModel, carrying its Source, jointly born installation identity and actual current main package/frame association from that same call. Do not create an opening_pair snapshot, new-model strong/Weak clone, late attachable token or equality/address dictionary to keep it alive. The original caller's held old graph stays its own old graph. Existing scoped-loader/opening-pair callers remain a separate actual custody path and do not inherit this narrow unique-owned route merely because the identity API can return a token.

Native preservation requires BOTH the lower Some from the real visited preparation and the existing actual no Field-slot installation. The old field comparison remains the installation decision, not semantic authority. Any actual selected field push/install, owner replacement/discard, second unsupported owner, bypass or ordinary non-read preparation invalidates this finite custody. A lower Some without actual no install, or no install without Some, cannot restore it.

The existing whole-preparation bool is NOT the certificate. It narrowly tracks successful Field installations and does not summarize every later style/identifier/relationship/section/signature/package/frame/Source operation. Public cache equality, changed=false, pointer equality, retained original bytes or a stable Arc allocation cannot replace the lower semantic handback and actual Native custody chain.

Keep provenance owned by the actual moved DocumentModel handle, not a second model graph. The prior narrow private preparation gateway temporarily takes that provenance, clears the ordinary opening token as before, obtains exclusive mutable access to the real value if possible and keeps proof inert while the SAME substantive operation runs. Arc::get_mut establishes only that exclusive borrow. Failure retires continuity without skipping or retrying old preparation or inventing an error. Ordinary unknown DerefMut and whole unproved replacement invalidate. Preserve all real debug aliases, debug reference clones, old oracles and genuine COW/dissociation, even when they prevent this narrow route.

Default invalidation also applies outside the model payload: actual main package-part replacement, parent Source replacement, root/body namespace/frame change and read-installation replacement retire the association. No equal-byte/equal-model repair or post-hoc serializer comparison creates a new one. A later genuine joint birth needs its own actual required operation, not automatic renewal of a stale record.

Each existing gateway may preserve ONLY its actual selected no-main-write branch under that owned custody. Keep the continuity packet's finite matrix: prepare_current_field_models, ensure_referenced_hyperlink_style, bookmark/TOC canonicalization, drawing canonicalization, section/header/footer reference sort/remap, actual relationship edits, dirty related flush/refresh, whole flush and actual main root/body frame updates. A known empty actual section-reference branch may be inert despite mutable descent. Nonempty sort/remap, actual main marker/drawing patch, whole reread or model/source/frame replacement invalidates. Related model change is not automatically a main semantic change, but a same-Source family read may independently replace the current main read installation.

The second WHOLE template_programs_scoped still runs at its existing position and performs its real flush/inventory work. Carry the same custody through every actual gateway it reaches. After it returns successfully and again at the exact raw-discovery selection frontier, check actual still-owned model custody, original current main package Arc, actual Source Arc and unchanged owned root/body/frame association, then call document_read_identity_is_current on THAT exact Source/identity. Preserve its actual errors and declines. First-read success, first-flush identity or a previous checker observation cannot substitute for these current checks. No checker observation extends validity across a later mutation.

### Three semantic gates and terminal boundary remain hard

Root's sealed12 actual test resultd5ec980a38d7726355cf4689a4fcc9ef3ba1e79060d586fa8625c6ad0ee1aaa4 demonstrates existing one-read/one-move/same-operation whole-preparation constructibility for exact PAGE202: first inventoryOk1, readOk and complete preparationOkfalse with public PAGE/cache facts and held original. Its source/runtime independent assessments stay separately attributed, and this append does not independently reapprove its author's test. It does not execute preservation or identity APIs, later raw discovery or public render repair.

All THREE gates remain mandatory source qualification: Q437's actual early-read error/effect order, Q438's real semantic no-rewrite/current-model custody, and exact Original-versus-frozen role/input/copy-work qualification. The first two material directions are selected here subject to draft assessment, not proved by prose or delayed until an imagined completed implementation. Source must qualify their actual callable/borrow/type/behavior/cost constraints and return any concrete contradiction as the next registered sprint finding. Actual success of one ordinary preparation does not prove those gates or motivate a new protocol.

The role-union contract remains exact. First unchanged-original inventory's XML field classification does not activate frozen Field work. Actual initial reader facts/publication do not themselves activate current allowance. One from-read preparer must not be combined with an earlier frozen activation. Actual Original activation and later Source copies share the original-piece raw interval union, while current semantic dedup sets differ. Preserve new genuine publication coverage and every later real selected-copy debit. Exact frozen retained-source/current and new Original image/current correspondence is a qualification requirement, never a subtraction, reset, quota or unmeasured duplicate/zero-grant claim.

Terminal discovery remains separate and UNSELECTED as a new callable. No terminal/checker signature is hidden in these three APIs. The earlier cold contract explicitly supplied no exact terminal-discovery signature, so this appendix does not fabricate one or certify terminal SourceReady. Source qualification must resolve its actual substantive seam before any shortcut: complete physical EOF absence of successful Event::Start local txbxContent, including foreign/opaque depth and normalization closure, supported actual scalar owner/frame/current-source semantics, old operation/map/Field/sticky/exclusion/operand/resource effects and error order. Current replace_original_template_literals constructs a real Source/output even for empty discovery. No Native bare-bit early return, deleted copy counter, reused output memo or an API named only in prose may bypass that actual work. A genuinely indispensable changed callable is a concrete contract finding/Root choice, not permission to add a speculative fourth method.

This appendix grants no skipped factory, writer publication, new Source role, restored ledger, renewed allowance or no-extra-work claim. Maintain the original hard physical202/SAMEreaderArc/factory0 and desired publicOk0 as actual required outcomes. No paid unsupported read, comparison stamp or no-change count substitutes for them.

### Exact prospective files, API risk and verification

The selected Q437/Q438 implementation locations are existing crates/rdocx-oxml/src/document.rs for joint read/install/checker/opaque public types, crates/rdocx-oxml/src/text.rs for the real preparation effect and class-owned Field semantics, crates/rdocx/src/document.rs for actual Model/Source/package/frame custody and existing gateways, and crates/rdocx/src/template.rs for exact first/second-inventory and raw selection ordering. Tests go into those existing modules/entrypoints. No new crate/module/source file/trait/generic/flag or Field public getter is selected. Terminal factoring may involve existing placeholder.rs, but no separate terminal edit/API is authorized by this four-file direction. Current Field958 and unrelated product behavior remain constraints.

Extend HLD impact to the exact docs/hld/03-architecture.md,04-opc-and-packaging.md,10-bindings-spec.md and14-development-backlog.md entries for these public opaque types/three methods, current model/source/reader/owner roles, explicit Q437 error boundary, actual paid producers and provider scope. Write implemented intent before feature verification, not draft history. Public Native error behavior and doc-hidden lower Rust additions require actual consumer compatibility/auto-trait review and final three-host SemVer/F321. No binding API, stable ABI, patch-compatible assumption or publication follows.

Preserve one-move/read/preparation actual component evidence, explicit first-stage failures, relevant malformed/stale/family-replaced/current-mutated/foreign/pending/normalization/install/alias/custody controls, real role/copy/resource discriminators and semantic mutants with exact restoration. These are current-source LOCAL/strict/scoped/independent-microscope obligations, not demands to rerun final suites per draft. Actual provider F331/F363/F393 completion, all18/allA1-A12/B1-B4, current F355 and sibling scope, memory/peak/concurrency/work/error coverage and exact formal lifecycle remain due. Run final integrated49 without re-recording, Word/schema/oracles, NativeAll/PythonAll/quiet RSS/timing, binding/SDK/WASM/packaging union, hostedCI, three-host SemVer/F321 and sprint-review/close once on the final integrated source. No final rider or existing failure is waived.


## Root Q437/Q438 selection and Q441 metadata correction

Root selects the exact early-read and no-rewrite/custody direction above under the standing ruling. Earlier reserved/proposed wording describes its author snapshot, not an unanswered user choice. Independent pass1 found only the omitted HLD14 work-list entry. Root adds it to the actual governing HLD impact list and reconciles the risk paragraph with the selected three public methods/two types. The unchanged substantive assessment remains attributed to pass1, and independent finite correction assessment is pending. Terminal callable, source/role/work qualification, actual provider completion and formal approval remain open. No implementation or status change.


## Selected terminal boundary, Q-S961-INT-442

INT selects the explicit NEW discovery-only boundary for the narrowly qualified main-only scalar/current-read class from terminal packet96c3705f. Preserve reached actual shared model/read/Field/namespace-plan and Source/map/exclusion/sticky/discovery semantic checks and actual performed work. The conservative first direction retains the entire existing empty-replacement discovery walker and its actual final bytes/map copy, observes producer Pending before dropping those unused outputs, and returns logical empty discovery without requesting model emission or an outward discovery Source. Unexecuted output-dependent writer Results/debits are not promised. No imaginary reserve, cancellation/refund, subsidy, renewed input or extra factory/read/warmup. Exact writer-only semantic preflight extraction, current namespace plan and role/copy qualification remain hard source stops, no hard202/factory0/Ok0 achieved. Exact fourth callable awaits Q443 correction and independent assessment.

## Terminal preservation-token lifetime conflict, Q-S961-INT-443

INT registers a concrete prospective callability conflict in F362 terminal CALLABLES.md14, which borrows ScopedFieldReadPreservation at the later raw-discovery frontier. The selected sole plan722 consumes that outcome only at the synchronous visited preparation owner, joins it with actual Native no-slot-install and carries owned custody onward, with no reusable/Clone token. The later borrowed token is therefore unavailable under the selected contract. Adopt minimal correction without new attachable authority: preserve the synchronous handback and actual Native owned continuity, then use independently real current lower document/Source/read-class/semantic checks at the later call if sufficient. If not sufficient, return an exact explicit contract choice before source, rather than extending lifetime silently. Original packet stays immutable, author separate correction then independent assessment required. No implementation/formal status change. NextQ444.


## Selected corrected terminal callable, Q443 resolution

Root adopts the following reviewed complete correction and substantive terminal contract extracts. Earlier unselected-terminal and proposed/reserved wording describes historical drafting epochs. The exact fourth method below is the selected design direction, unavailable in canonical source. Preserve synchronous preparation-effect consumption and independently real Native custody plus lower current qualification. Independent q443-terminal-contract-pass1 reports zero defects, smells and nitpicks. Source/writer-only semantic factoring, namespace-root plan, role/image/copy funding, actual main-only EOF and hard202/SAMEreaderArc/factory0/Ok0 remain unperformed gates. No formal approval or implementation is granted.

### Q443 synchronous effect and late terminal correction

Normal supporting contract remediation only. Read original terminal96c3705f HANDOVER/CONTRACT/CALLABLES first, then the current sole F362 plan and progress. Governing plan at read is64ae1418842df0f02d986ef522f962c4588c04f04c6485f1cc758a0dac502dfc. Root has selected Q437/Q438 and Q442, and registered Q443. This packet allocates no ID and changes no canonical artifact or source. Original96c3705f is immutable.

#### Exact fourth callable

Remove the late preservation parameter. Keep the method name, result, actual document/Source/read identity, exclusions and Q442 no-output boundary:

```rust
impl ScopedWordOperation<'_> {
    pub fn discover_original_template_textboxes_from_read(
        &mut self,
        document: &CT_Document,
        source: &ScopedWordSource,
        read: &ScopedDocumentReadIdentity,
        excluded: &[std::ops::Range<usize>],
    ) -> Result<Option<Vec<String>>>;
}
```

This is the one prospective fourth public operation method, not an implemented API or another fifth method. Total remains the selected continuity three plus this corrected terminal, with the same two opaque public types in the whole API inventory. The terminal names only ScopedDocumentReadIdentity. It does not borrow/own/return/store ScopedFieldReadPreservation. There is no new terminal receipt, public predicate, getter, constructor, clone or extended token lifetime. Existing methods keep their signatures.

#### Three separate proofs, with actual lifetime boundaries

1. Synchronous preparation effect. At the actual visited Native owner, invoke the proposed prepare_template_field_from_read_with_preservation once, using the existing real preflight/registration/lease/normalization. Join its Some outcome with THIS original no-slot-install decision while those actual owner/custody borrows remain live. Consume/drop that outcome in the same branch, before ending the visit. A push/install, unsupported owner, None, replacement, bypass or different owner retires continuity. Native stores no opaque effect token, token reference or list of outcomes for later lookup. This retains sole plan:722-732 exactly.
2. Native owned continuation. Only that synchronous join preserves the candidate's already established current model/Source/package/frame/read association. The actual DocumentModel handle carries its own private continuity state through Q438's real no-write gateways, second WHOLE inventory and raw frontier. This records the history of the actual Native operation, not a transferable lower writer permission. Unknown mutation, actual model/part/source/frame replacement, current read-installation replacement or COW/custody failure invalidates it. No equality/address/changed=false, lower class bit or later successful terminal call can restore it.
3. Independent lower current facts. At the late call lower validates the actual operation/Source, current installed read identity, constructor-born one-owner scalar class and live current document/Field/source associations, then executes actual shared semantic/read/namespace-plan/map/discovery preflights. These are present facts and checks. Lower does NOT assert that it retained or recovered the earlier preparation outcome or that it independently knows Native's full gateway history.

Both2 AND3 are required for the Native shortcut. The lower result is logical discovery, not a certificate that the Native candidate is the one continuously owned reader model. An external lower caller can ask the lower operation for discovery under its actual valid inputs, but cannot use that result to attach Native custody to an arbitrary graph. A semantically equal cloned graph, same bytes/different package or a lost Native association cannot become SAMEreaderArc merely because current lower class checks pass. Native rejects that shortcut before the call and takes its old paid route once.

The division is sufficient at contract level without a retained token: Native proves the actual preparation/no-install history and continuous custody, while lower independently rechecks all facts needed for the current semantic operation. No claim previously owned by the synchronous outcome is delegated to a bare late identity. Actual source implementation must show both sides of the conjunction. If a real required semantic condition cannot be checked from actual current class/facts without retaining the earlier token, return that exact condition to Root before source readiness. Do not add a hidden prepared=true marker, external setter, latest-read registry or reusable permission to work around it.

#### Exact lower class and inputs

The same finite class is established during actual successful constructor/admission and read installation, as selected Q438 requires. Its existing bounded read metadata can contain the actual parsed FieldSource Weak and scalar shape/source anchor. The terminal reads that actual current installation's class, not a copied preservation token. No additional per-preparation fact/history/vector/Arc is added by this correction.

At the terminal, independently require one real direct scalar Simple owner, exact current/source/facts association and original instruction/cache/flags/legacy state, no changed cache/child/raw/pending/ordered/typed/alternate owner requiring normalization, and actual current model/root/body/frame semantic applicability. The source map/read registry must still join the live returned FieldSource, not merely equal values or a source_owner_id number. Q438 Native custody continues to prove current allocation/package/frame lineage. Lower class checking must not rely on a public partial equality or instructions named PAGE to establish these associations.

The full physical EOF/no-Start-local-txbxContent fact remains the one actual admission observation, including foreign/opaque depth. Empty alone is not Start. Source/frame/current mutation or a later installation/family replacement invalidates the relevant class/currentness. No AST classification scan, second parse, Source factory or manual input receipt appears. Lack of supported facts declines before model registration/lease/discovery. Membership and actually reached old errors remain their actual Result, not None.

Q438's private read metadata may have preparation-local state needed to mint its synchronous effect. This correction does not extend that state into a late transferable capability and does not require a new persistent prepared flag. The terminal's qualification is independently established from the actual constructor-born class, current facts and semantic preflight. It never asks a registry whether a prior Some was minted or consumed.

#### Corrected actual Native caller

At preparation, Some plus no-install preserves only Native's own continuity, then the opaque outcome is destroyed. Native retains its already selected read identity and actual Source handles, not a substitute effect. At the second inventory return and raw frontier perform the existing owned model/package/source/frame and installation currentness checks. Require the actual main-only raw part list and retain actual exclusion collection/merge order.

Call the corrected fourth method using the same actual candidate document, Source Arc borrow, original joint read identity and normalized main exclusions. There is no later variable named preserved, no token reconstruction from equality and no extra call to the preparer just to obtain one. Native's still-current custody is a precondition of choosing this call, not an extra public boolean argument or caller-minted lower authority.

Some(empty) takes Q442's logical empty main discovery path. None invokes the unchanged old producer/discovery path once without another joint read, frozen preparation or paid eligibility probe. A reached Err propagates with no fallback. A false/stale currentness observation never starts the terminal and does not invent an error, role or subsidy. Preserve actual wrong-operation/member errors at the selected existing checker/root positions.

The exact private read-output factor in corrected CALLABLES is unchanged: Source/model/read-facts checks and the actual returned-block-input/origin/registration/lease setup stay substantive shared code. The complete scalar writer semantic prefix and actual namespace destination/root-plan factoring still must be implemented and source-qualified. No former token was evidence that those writer-only checks had already happened, so removing it waives none of them. Actual roots-empty versus reserve/materialization remains a required discriminator, not a generic declaration-byte charge assumption.

#### Priority and metadata handback

| Reached phase | Outcome owner and exact correction |
|---|---|
| Actual visited preparer and old slot decision | Consume Some synchronously. Old Err stays Err. No late handback exists. |
| Native later no-write/currentness checks | Existing owned continuity only. A lost chain cannot be repaired by class equality, a lower checker or terminal result. |
| Lower current installation/class qualification | Actual document/Source/read facts, no preparation-token parameter. Unsupported declines before registration/lease/discovery. Actual membership/semantic error remains Err. |
| Shared model/Field/namespace-plan preflight | Unchanged Q442 substantive checks and reached partial effects. No unexecuted writer Result is promised. |
| Shared Source/map and empty-replacement discovery core | Preserve exclusions, registry Source failure, sticky, empty operand setup, cursor, full mapped walker and actual final bytes/map copy. |
| F353 producer/map Pending | Conditional future composition duty: when actual independently selected F353 metadata is composed, observe its creation-owner/public-root policy before output/map/carrier drop on both outcomes. Base F362 LOCAL stays independent of unapproved F353. All current registry/sticky errors and F362-owned new metadata errors remain mandatory. |
| Return Some(empty) | Only logical empty discovery, no Source wrapper, fact installation, role, grant, allowance, refund or renewed custody. |

No new metadata return or borrowed pending frame crosses preparation and terminal. All current normalized work/registry/publication state remains in its existing real operation and selected synchronization. The read identity is allowed to outlive preparation under its existing Clone-only contract, but grants only current installation at an observation. The opaque preservation effect's no-Clone/no-getter/no-attach rule remains unchanged. There is no new joint precedence policy between independent owners.

#### Exact change scope and remaining gates

CONTRACT.md and CALLABLES.md are complete corrected extracts with focused diffs against original96c3705f. The diffs remove the parameter and replace references to late preparation identity with actual current read class/Source/facts and Native owned custody. Their historical A/B wording is preserved as original proposal attribution. Root's Q442 selection and this CORRECTION govern. Original four-member packet and all earlier evidence remain unchanged.

No product file footprint or public type is added. Prospective code remains existing lower document/text and Native document/template, with the unchanged actual lower placeholder core. Storage loses the impossible late token reference and adds no new allocation, retained model, preparation marker or receipt. Existing read descriptor/control-block costs, Native continuity storage, real preflight maps/leases and full discovery-copy allocations remain required accounting, not measured or waived.

This correction resolves the specific prospective lifetime conflict by deleting the unavailable dependency. It does not complete actual writer-only semantic factoring, current namespace plan, source/role/image/copy funding, main-only full EOF qualification, hard202/SAMEreaderArc/factory0/Ok0, provider/local/strict/B1-B4/all18/HLD/API/SemVer/formal/final gates. No source/API adoption or execution is implied. Independent correction assessment precedes any canonical or source selection.

### Q443 corrected complete terminal contract extract

This corrected extract supersedes only the late preservation-token parameter and affected qualification/caller statements in original96c3705f. Q442 has selected the new discovery-only boundary. Historical recommendation language below remains attributed to the original proposal and is not an unanswered alternative. CORRECTION.md governs the synchronous-token versus Native-custody versus independent-lower-check division. No other public callable or token lifetime is expanded.

### F362 finite physical-EOF terminal callable proposal

Normal design-only supporting reduction begun against the ONE F362 plan9b0464bed59a79b77ba56e7fb8cf3318de1872e9e0cb6cbeb5cba7b1011f407d. During this phase Root adopted Q437/Q438 and Q441 in current sole plan6919a16008acbc079c86b20f1fa13de1cc7897e6b2d7524ef9b605b20d9c986e. That documentary advance is pinned separately, not silently treated as the old input. Read the current continuity amendment HANDOVER/APPEND, cold-terminal and role-union handovers/contracts first. Reserved Q437/Q438 remain Root's, and this packet allocates no ID. No source, API or error policy is selected. The known missing terminal seam is not reported as a new finding.

ND/NT are crates/rdocx/src/document.rs and template.rs. LD/LT/LP are crates/rdocx-oxml/src/document.rs, text.rs and placeholder.rs. All citations below are canonical HEAD2e9 unless an immutable scratch contract is named. No private live source or target was read.

#### Exact existing consumer and unavoidable distinction

NT2551 prepares raw textbox edits. It first builds physical exclusions, then ND54299 obtains ALL raw part Sources. For main, that unconditionally calls TemplateMainWriter::document_source ND11203, which selects source_model_document_from_read when reader_source exists. Only after Source enumeration succeeds does NT2608 call replace_original_template_literals with empty replacements for discovery. Empty discovered operands retain the resulting Source at NT2657, which is a no-op for main at ND54334. Main's copied discovery Source is therefore not a later main publication input in that branch, but it was still actually constructed.

LD6901's from-read model producer checks Source, validates the current model, reads actual returned facts, resolves returned_block_inputs, discovers/registers actual Field origins and creates a real template_read_source_output lease. It then calls write_part_contents, extracts actual bytes/map/events, drops the lease, creates a new Source, conditionally declares w14 through real composition and admits the actual final bytes. The writer repeats model resource validation, establishes root_binding_scope and writes XML declaration/root/body/end at LD14576. Field writing has actual admission/normalization and current/source/refusal checks at LT23826 onward. These are not all captured by the earlier prepare_staged_template_package boolean or the read-identity checker.

LD7968's replace_original_template_literals separately checks Source, builds the actual combined map and WordFieldInput, calls LP4085, then creates another Source. LP4085 validates exclusions, checks registry Source failure and sticky work, creates empty operands/matcher state, constructs a cursor and runs the real physical walker. Even for empty replacements it finally returns xml.to_vec and a map clone at LP4152. The preceding walker also builds actual bytes/map through textbox_transport LP3944. There is no new Field-output reserve at that final xml.to_vec statement to cancel or refund. Do not invent one.

Thus two different prospective contracts must not be described as equivalent:

- Exact old producer Result/effects: execute the actual model producer and old discovery materialization, retaining all write-time errors, emitted debits, map transport and copies. This does not achieve a skipped main model factory.
- New discovery-only terminal: no main Source is requested or returned. It can preserve the actual shared Source/model/read/Field pre-emission guards and discovery checks, but intentionally does not execute unused model serialization, its per-write resource Results or final copied Source construction. This is a substantive call/result boundary requiring Root selection, not a proof that every old Result/effect was preserved.

No current direction supplies a third route that both executes that actual old writer/copy Result and skips its producer. A dry-run/counting writer would still be another real emission, need exact bytes/maps and its real charges, and cannot be called factory0 or warmup-free merely because its bytes are dropped.

#### Exact smallest proposed external callable

For ONE qualified scalar direct owner, propose one additional doc-hidden public operation in existing document.rs, subject to the explicit decision below:

```rust
impl ScopedWordOperation<'_> {
    pub fn discover_original_template_textboxes_from_read(
        &mut self,
        document: &CT_Document,
        source: &ScopedWordSource,
        read: &ScopedDocumentReadIdentity,
        excluded: &[std::ops::Range<usize>],
    ) -> Result<Option<Vec<String>>>;
}
```

Some(empty Vec) means completed finite terminal discovery with no raw textbox logical texts and no Source/output materialization. None means unsupported/stale class, not a source receipt, error suppression or a promise to scan. No nonempty Some is selected in this finite API. The empty Vec has no payload allocation. The result is logical discovery only, with count0 by definition, not a copied Source/map, render count, identity renewal or work certificate.

This would add a fourth public method beyond the continuity proposal's three methods/two opaque types. It reuses those proposed types, creates no new public enum/carrier and is NOT available canonical API. Its exact name/signature must enter HLD10 and three-host SemVer/F321 if selected. Existing replace_original_template_literals and its return remain untouched for ordinary/nonterminal/real replacement callers.

Lower selects the complete class, never Native on a bare bit. It requires actual current document-read installation and the actual source anchor from that same successful read, the actual one direct scalar Simple Field class, no ordered/pending/nested/alternate owner rewrite, live current/private Field source correspondence and the complete physical source's no-Start-local-txbxContent EOF fact. This fact must come from the already-required full admission walk, not a qualified owner scan, local-name substring or a new parser. Empty txbxContent alone is not Start. Any actual Start of that local name, including foreign/opaque depth, excludes the class, exactly matching LP4322. Actual current model/namespace/frame continuity remains Native's independently required owned custody and lower class validation. Source bit or read identity alone is insufficient.

The proposed method is one substantive policy owner: it factors existing from-read pre-emission setup and actual discovery preflight, validates those real inputs, and returns the only supported terminal outcome. It is not an exposed boolean getter followed by a Native continue. Unsupported qualification must decline before mutation/registration/work setup, so the old paid route can execute once without a paid probe or duplicated activation. Source membership and established errors must retain their selected positions, not become None. A reached preflight Err never falls back.

#### Shared internal factors and stops

Use a private shared body for LD6901's Source/model/returned-input/origin registration and template_read_source_output preparation. The existing producer continues into its actual writer, extraction, lease drop, w14 and admission. The new terminal can use that same prepared context and drop its real zero-length output/lease without writing ONLY if Root explicitly selects the discovery-only boundary. It must not skip actual model/read/Field preconditions merely because the class is scalar. Preserve actual register_model_fields/original dedup decisions reached by that setup. Lease creation/drop, old partial registry/work effects and actual map clone/storage cost remain real. No extra operation or broad current activation is introduced.

Factor LD7968's actual Source/combined-map/WordFieldInput setup and LP4085's substantive exclusions/sticky/empty-operands/cursor setup into shared private functions in their existing files. For the selected conservative first source proposal, call the existing LP4085 function with actual empty replacements once, retaining its complete mapped walker, final xml.to_vec, map clone and all Results. Consume its actual logical texts and drop its actual copied bytes/map after public-root metadata observation. Do not introduce a second no-output XML walker or remove those physical allocations in this phase. The no-Start fact rules out paragraph callbacks, Field constructors and replacement matches inside txbxContent, NOT map/namespace/cursor errors elsewhere. Do not silently skip AlternateContent's actual recursive policy on a broader input. The narrow class excludes opaque/wrapper payload, and its source proof must establish that exclusion. No output memo or second comparison writer is allowed.

The final LP4152 copy still occurs in this conservative proposal. Only LD7968's new Source wrapper is absent because the new public contract returns logical discovery without a Source. There is no outward map to fabricate, freeze or substitute. Any actual work still executed is paid as before, including real mapped registration/leases and parser/map allocations. Failed old guards retain their errors and reached effects. When actual independently selected F353 producer metadata is composed at these roots, its separately owned creation-owner/public-root boundary must be observed before drop on both outcomes and cannot become None or empty success. This forward duty does not make unapproved F353 a prerequisite for base F362 LOCAL. Present actual registry/sticky errors and any F362-owned new metadata failures remain mandatory.

Actual write_field admission, normalization_work_budget and root_binding_scope errors inside the removed writer must either be proved impossible for this genuinely authenticated class or retained by a substantive existing preflight factor at the same relevant owner. No such complete extracted preflight exists today. Calling source_replacement to prove it would itself be a paid writer/materialization, not free qualification. This is an exact remaining semantic source-contract stop, not permission to duplicate policy in a hand-written validator. The field/no-rewrite handback alone does not assert all writer behavior.

#### Actual resource boundary and required Root choice

Canonical model_source_output at LT4322 sets field_only=true. Therefore ordinary declaration/root chunks in this producer do NOT automatically debit normalized generated bytes. A generic NormalizedWordOutput next-write overflow is NOT a proved PAGE counterexample. This distinction was resolved by source inspection during drafting before seal. No measured grant/refusal or F393 cause is attributed here.

The actual resource-sensitive Field branch is more specific. write_field_raw_output at LT23212 can reach published_field_root_plan at LT30338. That substantive plan performs actual Field admission, normalization budget and retained-root namespace geometry. If its real roots list is empty, emit_retained_roots_mapped_in at LT30524 returns borrowed bytes/map without materialization. If roots are nonempty, LT30552 reserves the real projected buffer before materializing it. reserve_inner_xml at LT6150, when enabled, requires emitted+projected <= allowance and otherwise sets the actual refusal. A nonsticky pre-emission ledger is therefore insufficient to prove this later producer fits. Whether this branch is nonempty for the EXACT jointly read PAGE/current frame is not established by this static packet. Do not assert an unreachable branch is a current PAGE failure.

This is a concrete mandatory discriminator for the selected class: source qualification must show the exact actual root plan and whether its real materialization/reserve is reached. A terminal with no output does not perform that emission or reserve. It must not manufacture a would-have-produced reserve merely to reproduce a counter, then cancel/refund it or use it as credit. If any actual semantic guard from plan construction applies before the new no-output decision, reuse that actual plan policy and preserve its Result. Actual remaining copy/Field demands elsewhere keep their existing charges.

The old discovery's final xml.to_vec and Source construction also occur even when no candidates exist, but are not selected-publication work on main's empty branch. A new result without bytes is a real output-contract change. It cannot claim those allocations, maps, old emission Results or debits occurred. There is no present completed proof that all exact PAGE writer-only failures disappear, nor a proved impossibility of a correctly scoped discovery terminal.

Root's requested explicit choice can now be stated precisely:

A. Require the actual old main emission and copied-discovery Result/effects at this frontier. Execute those producers once, preserving their actual checks and charges. This does not skip their factory and supplies no hard202 repair prediction.

B. Select the NEW discovery-only result for the fully qualified class. Keep shared actual Source/model/read/Field/plan/discovery preflight Results and reached work, while omitting unrequested output materialization and its output-dependent Results/effects. Retain any actual reached refusal, without imaginary production, subsidy, cancellation or renewed input. This is an explicit public Native compatibility and work-boundary change, not universal old-writer-result preservation.

Root recommends B for contract consolidation, subject to complete packet read and independent assessment. This packet recommends that same boundary and gives its exact callable above. CALLABLES.md names the shared private factors and actual producer branches. Semantic scalar-prefix, actual destination root-plan, current custody/map and role/copy-work equivalence still require source qualification. If an actually necessary old semantic check cannot be factored at that owner without a writer, stop at that exact call rather than relax it. No source lease or successful hard202 is inferred.

#### Native placement and exact priority

A call made too early can reorder errors. ND54299 currently obtains main and related raw Sources before NT2608 validates any discovery exclusions. Moving a single terminal that validates exclusions into Source enumeration can put main exclusion/sticky/map errors ahead of an old later related-source producer error. Moving all model pre-emission checks to the later per-part loop instead defers old main errors behind those related producers. A whole-render old-error promise is therefore unavailable from this signature alone.

For the ONE initial finite class, require the actual raw_text_bearing_part_names result ND54794 to contain only main, with no header/footer raw parts. This is an actual package/domain predicate, not a new flag or a claim that all documents meet it. The ordinary202 seed is the intended member but must demonstrate this premise in qualification. Notes/comments and other independently reached earlier work retain their existing paths. Related/multi-part extension is unselected, not silently reordered.

Within that main-only class, factor the existing raw-part iteration so it preserves actual part selection and exclusion normalization, then call the substantive lower terminal once at the old main producer/discovery frontier after both currentness checks and successful second whole inventory. Source remains the actual jointly read retained Arc. Only Some(empty) suppresses the old unrequested main model Source factory and outward copied-discovery Source. The actual lower discovery copy still runs and is discarded under the new logical-result contract. None executes the one unchanged old model producer and discovery route, without another joint read, warmup, frozen preparation or operation reset. Do not process scalar operands or retain a nonexistent output Source after Some(empty). The existing main-only empty retention is already a no-op, not a cached output.

No actual Native signature or opaque descriptor is installed here. The minimal existing product files remain the continuity proposal's lower document/text and Native document/template. Existing lower placeholder.rs supplies the unchanged substantive discovery call and tests may live in its existing module, but no new placeholder production factor is required by this conservative proposal. No new module/file/trait/generic/flag or general discovery system is selected. The public extra method/error boundary and main-only placement need independent contract assessment before canonical/source selection.

#### Priority and work table

| Stage | Exact retained or proposed boundary | Work/result consequence |
|---|---|---|
| Q437 initial resource/preflight/operation/first inventory/callback | Unchanged proposed continuity boundary | Actual reached errors/effects first. No read or terminal warmup. |
| Joint read, one from-read preparation, second inventory, custody/checker | Prior continuity proposal, not proven here | Real facts/publication/activation/copies remain. Identity supplies no funding. |
| Main-only selection and lower class decision | Read actual package/source/model/install facts | No cloned model, raw scan, grant or output memo used as qualification. |
| Existing model/read/origin/lease pre-emission core | Shared substantive old code if B selected | Preserve reached Results/partial effects and actual storage/leases. Complete writer-only semantic check extraction remains a stop. |
| Source combined map and empty discovery preflight/walk | Shared actual LD/LP policy | Preserve Source/map/exclusions/registry sticky/cursor/parser/namespace/transport errors, actual allocations and copy work actually executed. No operands accepted. |
| Unrequested normalized model emission | A executes, B explicitly omits | A preserves byte-dependent refusal/debit. B cannot claim that actual Result or debit occurred. No refund/compensation. |
| Final discovery copy and Source wrapper | Both execute actual LP xml.to_vec/map clone, B discards them and returns no Source wrapper | Actual allocations/errors remain. No role/work/refund or outward map follows. |
| Nonterminal/other parts | Exact old route once | No paid qualification fallback, no changed relative errors promised outside selected main-only scope. |

All values are actual source-backed conditional effects, not measured allowances, expected copy totals or successful hard202. No new quota, input, Field role, origin or normalized reserve cancellation is selected. B1-B4/all18, exact current role/image/copy terms, F331/F363/F393 providers, F355, G3/current-reader/terminal resource proof and all LOCAL/HLD/API/strict/formal/final riders remain. This packet is ready for Root's explicit boundary decision and independent contract review, not source preparation.

### Q443 corrected complete terminal contract extract

This corrected extract supersedes only the late preservation-token parameter and affected qualification/caller statements in original96c3705f. Q442 has selected the new discovery-only boundary. Historical recommendation language below remains attributed to the original proposal and is not an unanswered alternative. CORRECTION.md governs the synchronous-token versus Native-custody versus independent-lower-check division. No other public callable or token lifetime is expanded.

### Exact terminal callables and consumer placement

All signatures here are proposed, not implemented or approved. CONTRACT.md supplies the new result/error/work boundary and retained source references. Public surface is one fourth operation method reusing the continuity proposal's two existing proposed opaque types. No other public API is selected.

#### Public operation

```rust
impl ScopedWordOperation<'_> {
    pub fn discover_original_template_textboxes_from_read(
        &mut self,
        document: &CT_Document,
        source: &ScopedWordSource,
        read: &ScopedDocumentReadIdentity,
        excluded: &[std::ops::Range<usize>],
    ) -> Result<Option<Vec<String>>>;
}
```

None declines the class BEFORE model-origin registration, lease creation or discovery execution. It does not swallow a reached error. Some(empty) consumes the one actual discovery result after required shared checks and returns no Source. No replacements parameter is accepted. Nonempty operands keep their existing public API and exact conflict/matcher/replacement policy. Empty operands do not manufacture a matcher or promise to check conflicts that cannot exist.

Eligibility is lower-private actual class validation plus actual operation/read-installation identity and independently checked current scalar read class. It is not just a native bool or public QName/Field getter. Require the complete existing admission EOF observation with no successful Start whose LOCAL name is txbxContent at any opaque/foreign depth, actual current scalar Simple shape without raw/ordered/nested alternatives, and exact current source/facts correspondence. Absence of qualified Word owners and absence of a substring are insufficient. The Source's whole-input association must remain the actual one observed by that admission. Failed/incomplete admission, unsupported or stale metadata, a current mutation, Empty-to-Start change and mismatched scope/frame never yield Some.

#### Shared private model-output preparation

Keep check_source, document.validate_resource_limits, successful read_facts lock/as_ref and original error order in both existing producer and new terminal. Preserve the actual returned-facts mutex guard for the same lexical old operation interval. Do not clone an installation or release/reacquire it to simplify lifetimes.

A minimal shared existing-document factor after those checks is:

```rust
fn prepare_read_document_output_from_facts<'op>(
    &'op mut self,
    document: &CT_Document,
    reads: &ReturnedWordRead,
) -> Result<(
    crate::text::NormalizedWordOutput,
    crate::text::TemplateWordWriterLease<'op>,
)>;
```

This is the actual LD6917-6936 loop over read body indexes, returned_block_inputs, template_model_field_origins, register_template_model_fields and template_read_source_output. It is not another public root or forwarding wrapper. Existing source_model_document_from_read keeps its actual writer/extraction/drop/w14/admission continuation. New terminal uses the SAME setup once and no writer. It drops the actual empty output and lease at the declared synchronous boundary before discovery, retaining reached effects and the current identity check. Exact borrow/drop preservation is source qualification, not a claimed compiled return type.

This factor alone does NOT include every writer-only semantic check. For the strict scalar Simple class, extract the substantive unchanged-source Field prefix used by write_field_with_result_properties at LT23826: actual Field admission, normalization_work_budget, real source context/instruction/form/flag/lock selection and unchanged raw-source selection. Share it between that existing scalar writer branch and the terminal semantic preflight in existing text.rs. The old writer still owns all actual write-time effects. The terminal obtains only the actual selected raw/plan inputs and Result, not emitted-byte authority or a new source fact. Do not invoke source_replacement, serialize a private comparison candidate or copy the branch into a competing validator.

Likewise preserve LD14576's current model/root-binding semantic preflight without pretending declarations were emitted. Field retained-root plan construction at LT30338/30402 must use the exact current destination facts derived by the same real root/body/paragraph start policy, not an ambient invented emitted scope. A pure borrowed start/context plan can be shared with the actual writer, but prospective declarations do not become emitted bindings or Source roles. Its concrete source factor must return any original plan/context error before accepting terminal eligibility. If the actual policy cannot provide this exact no-writer semantic preflight, that specific owner remains a source-readiness stop. Root's boundary omits unused buffer emission/reserves and, under the explicit property Result amendment below, the entire unrequested property-publication subtree. It retains these actual destination/Field semantic checks. It does not promise property writer Results or full-writer acceptance. This is the precise remaining factoring obligation, not a claim a method already exists.

#### Actual discovery call, not a new walker

After accepted model/read/Field semantic preparation and lease drop, execute LD7968's real map construction using this actual Source:

- check_source at its reached root position, actual source_map.with_word_source and actual publication collector.
- WordFieldInput with actual initial_delivery, owned combined-map Arc and actual operation registry.
- Call existing LP4085 replace_original_template_literals_in with source.as_bytes(), actual normalized exclusions, the literal empty replacements slice, that input, the SAME field_work/template_copy_work/template_datums.
- Retain its actual exclusions -> registry Source failure -> sticky -> empty operand setup -> cursor -> full walker order, every actual namespace/map error and the final xml.to_vec/map clone.
- When actual independently selected F353 producer/map metadata is composed, observe its real creation-owner/public-root error policy before extraction/drop on both outcomes. F353 must wire and qualify that future duty at these roots. Base F362 LOCAL has no unapproved F353 prerequisite. Never use discarded actual failures as success, and retain every current registry/sticky failure and F362-owned new metadata error now.
- Move the actual texts Vec into Some. Actual count must be zero and texts empty for the accepted physical-absence class. These are mandatory qualification assertions. The implementation must not invent another success or retry path if they contradict the class.

The returned copied bytes/map are dropped. Their physical allocation/copy still happened and is included in work/storage observations. No new ScopedWordSource, constructors clone, operation Arc or outward publication map is returned from this method. It adds no read_facts installation, Field current activation or input registration. Existing lower functions still contain the only textbox policy implementation.

#### Exact Native consumer and order

In NT2551 keep actual exclusion collection/merge/sort and its existing empty-range removal. At the existing raw-part selection frontier obtain the actual names once. The initial supported domain requires names to contain only the current main part, as ND54794 can actually report. Do not apply this initial new call to multi-part headers/footers merely because main is terminal. This avoids moving discovery errors ahead of formerly earlier related-source constructors.

For that main-only predicate, retain the actual jointly read Source from main_sources and its current candidate-owned continuity. Perform Q438's current custody/package/frame/source/identity checks after second whole inventory and at this frontier. Invoke the lower terminal once, on the actual candidate document, actual Source/read identity and main's actual normalized exclusions, after Native has independently established its continuously owned custody. The new lower model semantic preflight runs before discovery preflight, matching those two old stages' order. On Some(empty), return the existing empty edits/count result from prepare_unowned_textbox_edits. No output Source is available to retain, and main's old empty retention was already a no-op. Actual Source202 remains the same retained input, not new output.

On None, execute existing ND54299 Source enumeration and NT2608 discovery once. On reached Err, propagate its actual error, never continue the old route. No additional read, paid model factory for eligibility, hidden warmup, frozen-preparer retry, second operation, allowance reset or fabricated map is used. Existing public render still proceeds through all later ordinary phases after successful empty raw discovery. This new call does not itself assert whole renderOk0.

Private Native signature spelling can remain within the existing Document/template helpers. No new public Native method or general tagged raw-source system is required. The substantive consumer owns package/custody and actual exclusion/part selection, while the lower method owns semantic/source/discovery policy. This is not a forwarding-only helper proposed as new authority.

#### Mandatory qualification and exact stop

Positive: actual first original202 Source, one joint read, one from-read preparer, successful lower preservation/no-install custody, complete second inventory, main-only names, exact still-current install/frame, original no-Start-through-EOF observation, real shared model/discovery preflights and logical empty result. Actual old caller state remains held. Then separately qualify full physical202/SAMEreaderArc/factory0/Ok0, role/image/copy work and actual ordinary final pipeline. The earlier successful read/preparation body proves none of this new method.

Negatives: foreign/opaque local Start, Empty changed to Start, malformed or incomplete EOF observation, unknown descriptor, changed scalar/cache/flags/lock/instruction/typed/ordered/nested/raw/current root, wrong/cross-operation/expired/family-replaced installation, same bytes/different package, changed frame, failed preservation or slot install, real alias/COW loss, multi-part raw names, invalid exclusions, Source/map/registry failure and sticky admission. Unsupported can decline only before preparation work. Actual reached semantic/resource error remains Err. Current Namespace/Field plan materialization must record its real roots and projected reserve conditions, not generic next-write assumptions.

The exact remaining risk is whether the source implementation can share all scalar writer semantic preflight without actual emission or priority drift. No full extracted check exists today. The concrete owner and prefix above, not absence of a method by itself, define the source obligation. An actually necessary write-side-only semantic effect would return to Root before source readiness. No actual counterexample to this narrow class or guarantee of success is invented.


## Normalization-local effect and prior freshness, Q-S961-INT-454

INT selects the precise normalization-local meaning of ScopedFieldReadPreservation. Some certifies that THIS real preparation normalization did not replace or write the selected current Field's semantic/source/cache/flag/pending/child/ordered state. It does not independently certify equality to the initial read or absence of earlier direct public edits. The descriptor must still be constructor-born, bound to the genuine parsed FieldSource and actual current installation, not an arbitrary value/memory comparison. Observe the actual existing no-write branch, never infer the effect from equality or changed=false.

Prior edit invalidation belongs to actual continuously owned Native custody, established before the preparation call and retained only by the synchronous Some plus actual no-slot-install join. An existing public cache/dirty/lock/instruction edit that leaves the finite storage/source class eligible may still receive Some if THIS normalization truly writes nothing. Such Some neither repairs lost Native custody nor qualifies original values. Tests must retain changed current values and distinguish the effect from freshness, not falsely require None solely because no historical edit marker exists. Stale read installation, unsupported current class or actual normalization replacement yields no effect, with the original old Result/error/work order retained first. Normalize=false yields no effect.

Q443's later terminal still independently requires its actual original/current instruction/cache/flags/legacy and Source/model/namespace semantic preflight, alongside Native history/custody. This choice does not weaken those terminal guards or introduce a prepared-history flag, snapshot, equality certificate, mutation counter, receipt, role, input or grant. Some alone or combined only with installation currency never establishes SAMEreaderArc, Native semantic currency, funding or shortcut eligibility. Source implementation must show the full conjunction.

Root selects this refinement from the exact stopped-before-code packet9957b6a3 and its citation supplement04e0535f. It resolves the source-observation meaning, not an implemented API or completed Source/funding proof. Independent finite contract assessment precedes further source execution. NextQ455.


## Family read class initialization, Q-S961-INT-457

INT registers actual lower check95052 terminalbb0adb exit101 E0063 at private document7842/7892. The new scalar_field_class field was omitted from the two explicit successful paragraph/note-family ReturnedWordRead literals. Adopt None beside document_installation: None, preserving the selected family replacement retirement policy. Exact two-line existing-source correction and independent finite assessment precede retry. Original failed check/source remain. Compiler feedback is not semantic RED, no runtime or formal credit.


## Native whole-preparation continuity gap, Q-S961-INT-459

INT registers the actual candidate whole-chain failure at Native document59911. Check95606/5fe33e and compile32436/b50886 pass without diagnostics. Direct joint birth/no-slot plus six real retirement controls pass, but actual complete preparation returns Ok(false) and its required retained custody is absent. Second inventory is unreached. The bool remains a Field-installation observation, never a no-write certificate. Preserve the failed producer and all required calls/oracles/writes. Diagnose the first actual retirement before choosing a concrete gateway correction or contract escalation. Do not restore proof from equality/changed=false, skip old work, renew lost custody, weaken the assertion or claim semantic predecessor RED.


## Q459 finite numbering gateway correction and actual continuity qualification

The first actual loss is now attributed on the concrete custody-bearing Native path. Diagnostic runtime16manifest0a2e643e66a541daf87616ec69cac2250bc88b6238e43beb235177afd644bff1 records genuine fields.finish unique/preserve/one owner, all stages retaining custody through refresh, then numbering.restore.before=true, actual unknown DerefMut and numbering.restore.after=false. Independent diagnostic runtime pass1 is clean. False remains the Field-installation result, never a whole-operation no-write certificate.

INT adopts the narrow existing numbering-restoration gateway correction from source17manifest7d27798f98d09435e4cd21a6f972d4137ae31f40e16c477cfe8413b743fa9927. The same lazy visitor now obtains the existing exclusive preparation borrow. The unchanged real predicate clears custody before any actual paragraph get_mut and num_id assignment. Existing uniqueness/Weak failure retires before COW, default unknown mutation still retires, and no absent record is renewed. Original snapshots, actual numbering/document Result, restoration/error schedule, debug oracles, all thirteen diagnostics and every assertion remain. Independent sourcepass1 reports zero defects, smells and nitpicks.

Actual corrected runtime28manifestc74fd4176dd4e7f3ba67462e35bfdc3fb68448835305ec5e7210deb18e76dfab is retained at .claude/scratch/F-X362-q459-numbering-restoration-run-20261121. Root authenticated all5567 before/after/post inputs. Private Nativeeed649802a53cba93b1dcb56454acbf3c263e7711b6123f8ee361144cf5b5407, Templatea9eb and lower903a/textb50 compile/check without warnings or errors. Saved91b3ed0a72d878c661139d8e3d305b1068a96b7b87b6926fec8673c704396d5e7d runs six positively discovered exact bodies once each, all0 and each one pass/1312filtered. The unchanged whole-preparation body now reaches actual second WHOLE inventory and two later direct currentness checks. Seven real intact/retirement setups and four affected old controls pass. The old deliberately caught callback panic remains its intended rollback control. The independent runtimepass1 reports zero defects, smells and nitpicks and INT adopts only this finite outcome.

Q459 is resolved for this concrete private prototype gateway. The later two direct calls exercise the currentness gateway used by the raw frontier. They do not execute the actual raw consumer, fourth lower terminal or shortcut. No universal restoration-write/error/COW qualification, SourceReady, original/frozen funding, hard202/factory0/Ok0, public PAGE render success, canonical implementation, formal approval/provider completion or final union follows. The next source gate remains Q443 actual shared writer-only semantic and namespace-plan factoring, followed by real terminal/caller/role/copy qualification. All original failed epochs and pending F362 gates remain intact.


## Q443 selected admission-observation feasibility prefix

Root fully read the Numbering-authored source-feasibility packet .claude/scratch/F-X362-q443-fourth-terminal-source-feasibility-20261121 and independent Ruby contractpass1, zero defects/smells/nitpicks. At that prefix selection its scalar/map/root/QName factors remained unimplemented. The later property Result decision below retains those real source obligations but supersedes an unavailable F353 prerequisite with conditional future composition, without weakening present actual errors. No terminal or narrower paragraph/root-state domain is selected by this prefix.

Select only the already required full-input admission-observation handback as the next private source-feasibility milestone. In the EXISTING classified admission event loop observe every actual Start with local name txbxContent before namespace/admitted/opaque dispatch. Empty does not count. Publish a private success-only complete-EOF observation from this actual pass, using its real balance/completion state. Unsupported or incomplete observation stays unknown without changing old EOF acceptance or any old parse/resource Result. Do not use the narrower typed cost predicate, substring/AST scan, second parser/pass or cached constructor facts shifted across derived bytes.

Carry the actual observation through the existing private admitted result into the actual successful document read installation/scalar class. Unknown/family/default and failed installations grant no fact. A minimal private optional boolean in the existing class/read storage is sufficient. Preserve existing currentness/replacement invalidation. This is current constructor data, not a prepared-history token, Source permission, new input, allowance or proof of Native custody. The existing three methods retain their contracts and must not silently decline merely because the future terminal's physical absence fact is false or unknown. No public getter, fourth method, new type/module/file/trait/generic, namespace installation or terminal shortcut is selected.

Use the existing lower document/text files only as concretely necessary. Preserve all existing behavior, counters, errors, assertions and old test bodies, allowing only strictly required private initializer syntax with explicit inverse/protection disclosure. Add meaningful ordinary existing-module tests for complete no-Start, genuine foreign/opaque/Word-aliased Start, Empty-only versus Start, incomplete/failed old admission and family/read replacement where available. Every positive fact must come from the actual constructor/admission and real installed read. A private observation in tests is not a callable terminal or new authority. No fabricated source/class, controller, custom runner, warmup or overflow-sized input.

Author exact before/prepared images and full directional/protection/input proofs, including actual retained metadata size/cost changes or explicit pending measurements. No unperformed allocation/funding claim. Independent source assessment and separately selected ordinary check/body qualification precede finite adoption. Formal status, fourth-terminal source readiness, namespace/scalar/map/F353 provider, actual raw consumer, role/copy/hard202/public PAGE and final union remain pending.


## Finite admission-observation prefix qualification

INT fully read the20-member Field source candidate e09fd15c and independent sourcepass1zero, then the actual25-member runtime ebab75eadb4d377facd5123b7da3c66ebe42f91912333c5b6c16d03396f10d88 and separate independent runtimepass1zero. Only private lower documentff402 changed. Root authenticated all5567 before/after/post bytes/modes. Actualcheck70941/26342b and lower LIBcompile78310/6d3b85 exit0 without diagnostics. Saved94 96fb5162caab58c6e2ecff68837d70f2ff2164ece8f9e097b54b651acfaaa1fa supplies five positively discovered exact bodies, all actual0/onepass1367filtered.

Accept the private actual physical-fact producer/handback/replacement compatibility for those cases. Fourteen real payload/preparation rows distinguish absent, foreign/Word-aliased/unqualified opaque Starts from Empty/CDATA and show that false absence does not gate existing preparation. Actual charged derived bytes receive their own false fact while original true and both source-specific identities survive. Both incomplete fixtures actually return their old mismatched-end errors, so the conditional accepted-incomplete None branch remains unexercised. Real duplicate-body legacy/joint errors match. Actual joint/family/legacy replacement and stale/unknown behavior pass, as does first-copy then second-copy refusal with only the genuinely surviving old installation/input state.

Actual after-layout sizes are40 for AdmittedWordSource,120 for ReturnedWordRead,528 for ScopedWordSource and1 for Option<bool>. No old-layout delta, allocation count, RSS, timing or funding is measured by those values. The six earlier Native continuity cases keep their actual903a epoch and were not rerun atff402.

This closes only the selected private admission-observation feasibility prefix. It does not implement the fourth terminal or qualify actual raw-consumer/public PAGE success, current Native full chain atff402, paragraph/root/namespace/scalar/map preflight, F353 Pending integration, SourceRole/copy funding, hard202/factory0/Ok0, SourceReady, provider/formal completion or final union. Q460 shared Body-owner preservation remains a separate required policy before final namespace-plan adoption.


## Selected Q443 discovery-only property Result boundary

Root fully read HND/full57-line DECISION/PINS and authenticated all22reference/twooutput pins. Adopt independent Model contractpass1 zero defects/smells/nitpicks at .claude/reviews/F-X362-q443-property-result-boundary-contract-pass-1.md, fully read. Select the following exact new operation Result/work boundary and finite dependency reconciliation. This amends the stronger property-prefix requirement, keeps the full scalar/pPr domain, and grants no source/API availability or formal approval. Existing actual property writer analysis remains historically accurate, not an impossibility claim or a requirement to build its nine-owner recipe for unused output.

#### Recommendation

Select an explicit discovery-only property Result boundary, retaining the COMPLETE existing strict scalar domain including Paragraph.properties. Do not require the nine-owner property producer recipe merely to reproduce errors from unrequested property output. Do not invoke a writer and discard its error. Omit the unused property publication operation itself, and retain every required Source, current-model, Field, map and actual destination-root semantic check.

The selected fourth terminal returns registered mapped original-textbox logical discovery. It does not return XML or a model Source, and it is not a certificate that the entire graph can be serialized. The sole contract expressly selects new discovery-only Result B, omits unrequested output-dependent Results, and denies universal old-writer equivalence at `.claude/plans/F-X362-design.md:930`. The phase table already says no unexecuted writer Result is promised at `:842`. Its mandatory Field admission and destination-root semantics at `:1004` and `:1006` remain necessary to qualify THIS discovery operation.

The preceding property packet deliberately described the stronger property-prefix obligation before this choice. Its section6 alternative is now the recommended explicit amendment. This does not retroactively claim an existing complete preflight, old Result equivalence or that a positioned property producer was pure. Its transformed-byte analysis remains accurate for an actual property writer.

#### Exact scope of the changed boundary

The real paragraph writer checks extra-map alignment, snapshots the destination and calls properties.write_xml_role_in before traversing runs and Fields at `.claude/scratch/F-X362-q454-read-effect-source-prep-20261121/prepared/text.rs:22560`. PP write_xml_role_core branches through generated modeled pPr, positioned replay and ordinary output at `crates/rdocx-oxml/src/paragraph_properties.rs:1437`. Its positioned producer parses generated bytes at `:2225` and dispatches raw border/tab merging at `:2344`. These are real operations with real errors when requested. The prior PROPERTY-PREFIX-CONTRACT sections2-5 records the complete rPr, sectPr, change, border and tab schedule and pins each owner.

For this terminal, omit that whole unused pPr publication subtree: modeled property serialization, generated pPr/rPr production and reparsing, property-only namespace restoration/replay, border/tab snapshots and output merges, and their errors and allocations. This includes pure property-publication rejection if it only governs the omitted subtree, such as the numPr namespace-shadow guard at `crates/rdocx-oxml/src/paragraph_properties.rs:1560`. Classification is by the actual call and its purpose, not by globally removing a helper or matching an error string. The same helper reached by required Field/root/map preparation retains its actual error.

A pPr-local binding belongs to a child subtree, not the sibling Field's paragraph destination. Removing pPr output therefore does not authorize skipping actual root/body/paragraph start policy or fabricating an emitted namespace environment. Paragraph owner attributes and retained Field root/QName context still require the shared substantive no-writer plan selected at `.claude/plans/F-X362-design.md:1006`. Q460's current Body-owner policy remains a separate unresolved input to that plan. No blind original-header graft, fake Source or ambient prospective-emission scope is selected.

Do not modify self.properties, pretend it is None, narrow eligibility, parse a substitute property graph or add a second validation scan. Existing property writers and all their real callers keep their current algorithms, results and work. A nondefault or positioned pPr remains inside the terminal's eligible full scalar domain when the other existing predicates qualify it.

#### Checks and work that remain mandatory

1. Actual document resource preflight, current document/Source/read identity and same-operation membership, complete current class and actual model facts. Native owned continuity is independently required and cannot be renewed by terminal success. These three distinct proofs are selected at `.claude/plans/F-X362-design.md:811`.
2. The actual shared read-output Source/model/returned-input/origin registration and lease, with all reached partial effects and errors. The existing writer retains its writer continuation. The terminal owns no new Source or authority. This is the factor at `.claude/plans/F-X362-design.md:908` and `:1002`.
3. Real scalar Field admission, normalization budget, actual instruction/form/flag/lock and unchanged raw selection, and retained-root geometry/namespace plan. These are discovery qualification, not unused pPr output. Preserve the shared substantive owner and Result at `.claude/plans/F-X362-design.md:1004`. Do not catch a reached Err and turn it into None or success.
4. Actual source_map/WordFieldInput and Source provenance, exclusions, Source resource failure, sticky error, empty operand setup, cursor, full mapped walker and namespace/map errors. Call the existing empty-replacement body once. It still physically copies xml and clones the actual map at `crates/rdocx-oxml/src/placeholder.rs:4085` and `:4152`. No new walker, output wrapper, grant, refund or free-allocation claim follows.
5. Any error already reached by earlier Native preparation and inventory remains reached in its current order. Unsupported eligibility declines before registration or discovery. Reached failures propagate without fallback, as selected at `.claude/plans/F-X362-design.md:1027`.

This is a changed internal Result contract with public Native consequences, not unchanged first-error equivalence. Property output errors omitted here may no longer precede later required map/discovery errors. That is the intentional boundary change requiring explicit selection. No mandatory semantic Source/root/map check is reclassified merely because it appears inside an old writer.

#### Sole caller and observable consequences

The initial Native consumer is main-only prepare_unowned_textbox_edits after the second inventory and owned-currentness checks, with the actual retained Source/read identity and normalized exclusions. Some(empty) returns the existing empty edits/count, None executes the old route once, and Err propagates. Related-part extension remains unselected to avoid reordering its earlier Source producer errors. See `.claude/plans/F-X362-design.md:934` and `:1023` through `:1027`, and the actual consumer `.claude/scratch/F-X362-q459-numbering-restoration-source-prep-20261121/prepared/template.rs:2778`.

Previously the eager raw-main model Source factory could fail on property serialization at this frontier. Under this decision it need not run for eligible discovery. A property-only refusal may move to actual later publication, or may never occur during this unchanged operation. The real pipeline returns Ok(count) when !changed at `.claude/scratch/F-X362-q459-numbering-restoration-source-prep-20261121/prepared/template.rs:4244` and `:4254`, before prepare_and_reopen_staged at `:4286`. Therefore do not promise all omitted errors are eventually validated. If later actual publication runs, its existing errors and commit-after-success order stay intact, with commit_template at `:4306`.

Some(empty) certifies only logical empty discovery under the qualified current input. It is not whole-render success, full-writer acceptance, arbitrary-graph validity, an Original role or a Native custody certificate. Existing public writer/save APIs retain their behavior. This decision needs an intentional public behavior/work-boundary rider, exactly as Result B already states. It grants no SourceReady, funding, hard202 or final integration credit.

#### Finite F353 dependency reconciliation

Treat the Q443 F353 Pending clauses as conditional forward composition duties, not an unavailable prerequisite for base canonical-lower F362 LOCAL. This is the only reading consistent with the explicit contracts: F362 A11 requires canonical lower without F353 changes at `.claude/plans/F-X362-design.md:81`, its named LOCAL gate expressly excludes unapproved F353 event/credit/core changes at `:101`, and `:157` forbids making frozen F353 extensions a prerequisite. F353 itself formally depends on F362 at `.claude/plans/F-X353-design.md:6`.

The actual frozen current error owner is FieldOriginRegistry::record_source_resource_failure/source_resource_failure at `.claude/scratch/F-X362-q454-read-effect-source-prep-20261121/prepared/text.rs:2704` and `:2715`. The existing discovery public work path checks that registry failure before sticky resource refusal at `crates/rdocx-oxml/src/placeholder.rs:3271`, and its real root calls the guard after exclusions at `:4094`. These existing errors are mandatory now, not conditional or replaced by a guessed Pending type.

The prospective F353 boundary is genuinely owned by F353 producer metadata and its actual public-root finalization. F353 selects the new lower compose/rewrite/recipe boundary after reachable old lower guards at `.claude/plans/F-X353-design.md:1026`, and explicitly denies a Source/Pending carrier at `:1028`. F362's references at `.claude/plans/F-X362-design.md:844`, `:912` and `:1016` must be reconciled to say: when the independently selected F353 producer/map metadata is actually composed, observe its actual owner/root result before output/map/carrier drop on both outcomes. Do not convert actual Pending into None or empty success. F353 must wire and qualify this duty when it introduces that metadata, including these shared terminal roots.

No current Pending API is claimed. There is no identified existing missing F353 primitive that F362 must acquire before its independent LOCAL gate. If the F362 factors themselves introduce fallible metadata, their actual new failure and public root must be explicitly owned, propagated and assessed in F362 before Source. A current F362 allocation failure cannot be excused by labeling it future F353. Conversely an unimplemented F353 hook alone is not a new base F362 blocker. This finite reconciliation changes neither existing error order nor F353's own future acceptance gate.


Actual shared Field prefix, current root/Body/paragraph semantic plan, registration/lease/drop/borrow implementation, F362-owned fallible metadata error ownership, Native continuity and public callable qualification remain source gates. Q460 actual Body policy is still pending implementation. This selection removes only the property output recipe and unavailable F353 prerequisite from the terminal readiness list. Require real property-only error versus accepted discovery controls, a !changed no-publication return, later real writer refusal where reached, and preserved mandatory Field/root/map/Source failure order, with held state, actual costs and no allowance change. HLD03/04/10/14 and final SemVer/F321 disclose the intentional Native Result/work consequence. No SourceReady, hard202/factory0/Ok0, funding, formal/provider or final credit.

## Q-S961-INT-494, concrete uninstalled paragraph-start callable

Independent source-factoring contract pass1 at .claude/reviews/F-X362-q443-source-factoring-contract-pass-1.md reports one defect, zero smells and zero nitpicks. The six-factor work list names checked QName arithmetic but does not give the paragraph-start extraction a concrete callable, explicit destination/policy inputs, returned ownership or existing writer adapter boundary. The actual root merger still reads ambient emitted w14 and ROOT_BINDINGS at frozen text.rs:1444 and:1450. Qualification reads ambient emitted context at:686 and:690. Actual paragraph root_record, qualification and scope positions are:22495,:22503 and:22510. Source pins and precise citations are in the review.

Adopt INT remediation: supply the local substantive root-merge and paragraph-start callable boundary for explicit uninstalled destination, omission and late-w14 policy before authorizing that extraction. Preserve the writer's actual root-record, paraId, qualification, scope/write and empty-paragraph ordering and real Results. Do not install prospective TLS, invoke a sink writer or infer API availability from QName length arithmetic. Steps1 to5 and that arithmetic have no separate reported defect, but no product source lease is granted by their proposed work list. Independent finite assessment precedes source selection. Body composition, terminal/Native integration and all original source/funding/formal/final gates remain pending.

## Q-S961-INT-495, strict-compatible explicit context arguments

Independent contract pass2 at .claude/reviews/F-X362-q443-source-factoring-contract-pass-2.md reports one defect, zero smells and zero nitpicks. The proposed prepare_xml_start_at, push_root_attribute_record_at and merge_root_attributes_at each have eight inputs under the known seven-argument strict gate. This is a prospective callable defect, not an executed compiler failure. The review finds no separate semantic contradiction in the explicit context, ownership or ordering proposal. Original Q494 evidence stays immutable.

Adopt INT remediation: select a narrow private concrete grouping of the actual destination snapshot, resolved omission guarantees and inherited late-w14 fallback for these shared substantive owners. Preserve the distinct frame omission policy, all actual role/source/emission inputs, synchronous borrows, lazy guarantee queries and old parser/merge/drop order. This grouping carries actual namespace context only and grants no Source, history or permission. Its multiple concrete consumers and exact revised argument lists must be named before source selection. No public API, trait, generic framework, forwarding wrapper or lint suppression. Independently assess the finite revised callable contract before code. Q494 and all original terminal/Body/storage/funding/formal gates remain pending.

## Selected finite Q443 shared source factors after Q494 and Q495

INT fully read the original source work list, the Q494 paragraph contract, the Q495 argument correction and all pins. Adopt independent contract pass3 zero defects, smells and nitpicks at .claude/reviews/F-X362-q443-source-factoring-contract-pass-3.md, fully read. Earlier pass1 separately assessed factors1 to5 and QName arithmetic with no separate defect. Q494 and Q495 are resolved at this concrete proposed-callable scope. Actual source, type, strict and behavior qualification remain pending.

Select bounded private source feasibility extraction in the existing lower document.rs and text.rs against frozen ff402221/b50bdbae. The exact six-factor work list, corrected context/signatures and substantive paragraph policy follow. The Q495 grouping replaces the old eight-input shapes, which are omitted from this current selection. Preserve the Q494 semantics otherwise. Authoring-epoch statements below retain their proposal provenance and do not supersede this selection. The sole current plan remains draft, with no formal implementation claim or provider completion.

The ordinary writers must remain complete and keep their actual Source/Publication behavior, input order, Results, scopes, drops and work. Do not implement the fourth terminal, change Native callers, combine the unapplied F352 Body policy, modify property writers or introduce new fallible metadata policy in this extraction. No new public API, file, module, trait, generic framework, suppression, Source authority or allowance. Add only meaningful parity controls in existing test modules, with all old assertions and source inputs protected. A complete frozen before/prepared packet, actual adapter census, directional byte proofs and independent source assessment precede any isolated live overlay or Rust execution. Final Body/terminal/Native, resource/funding, SourceReady, formal and final gates remain pending.

### Exact preparable factor work list


| Order | Substantive owner and proposed private signature | Lifetime, Result and compatibility obligation |
|---|---|---|
| 1 | LD6964 source-model producer: `prepare_read_document_output_from_facts<'op, 'current>(&'op mut self, document: &'current CT_Document, reads: &ReturnedWordRead, texts: &mut Vec<(&'current CT_Text, TemplateWordEvent)>, raws: &mut Vec<(&'current [u8], WordSourceMap)>, fields: &mut Vec<(&'current Field, &'a Field)>) -> Result<(NormalizedWordOutput, TemplateWordWriterLease<'op>)>` | Move LD6978-6996 body-index resolution, returned inputs, actual Field origin registration and existing lease creation. Keep check_source, document resource validation, mutex acquisition and successful-read error at LD6970-6977 outside in their current order. Returned lease borrows operation work, not local vectors. Existing writer continuation still runs once. |
| 2 | LT23955 actual Field writer prefix: `begin_field_output_prefix<'f>(field: &'f Field, publication_scope: Option<&[(&str, &str)]>, work: &WordOperationWork) -> Result<(Option<FieldPublicationLease>, Option<RootBindingScope>, Option<Vec<(&'f str, &'f str)>>)>` | Move the existing publication lease, conditional root reset, admission, own bindings and normalization budget. Keep both guards and owned bindings alive over the old continuation. Existing writer retains following New emission guard and every ordered/New branch. Terminal uses only its strict current Parsed Simple branch. No second normalizer, serializer or earlier unchanged test in the writer. |
| 3 | LT23353 raw-map owner: `select_field_raw_maps(raw: &[u8], field: &Field, publication_scope: Option<&[(&str, &str)]>, word_map: Option<&WordSourceMap>, work: &WordOperationWork) -> Result<(Option<WordSourceMap>, Option<WordSourceMap>)>` | Preserve real source pointer/length and registry predicates, supplied-map precedence and publication-owned range checks. Caller borrows selected/supplied/retained maps while returned owners remain live. No byte-equality origin, new registration or generated fallback beyond the existing branch. Actual map clones remain real costs. |
| 4 | LT30467 retained-root owner: `published_field_root_plan_at<'f>(raw: &[u8], field: &'f Field, publication_scope: &[(&str, &str)], destination: &EmittedBindingSnapshot) -> Result<Option<RetainedRootPlan<'f>>>` | Retain the actual second admission/budget, then actual destination bindings and publication overlay. Plan borrows Field source prefixes. Old writer obtains its real ambient snapshot at the same point and calls once. Terminal supplies an explicit uninstalled plan only after the complete owner context exists. Preserve the ordinary mapped branch's following map-length error order, distinct from final-validation transport. |
| 5 | LT377-503 namespace owner: `plan_emitted_scope(start: &BytesStart<'_>, parent: &EmittedBindingSnapshot, replace: bool, late_w14: bool, policy: u8) -> Result<EmittedBindingSnapshot>` plus `install_planned_emitted_scope(frame: EmittedBindingSnapshot) -> RootBindingScope` | Separate substantive declaration/default/foreign-wp/frame calculation from installation. Old writer still performs its existing snapshot, plan and installation at its old point. Terminal must never install prospective TLS. Frame owns strings/container metadata, not a borrow into an expired start or a manufactured Source context. |
| 6 | LT597-701 QName owner and LT22469-22512 paragraph-start owner | Reuse actual `generated_word_name`. Extract checked prefix/colon/local length arithmetic as `checked_generated_qname_len(local: &str, plan: &GeneratedWordName<'_>) -> Result<usize>`. Factor actual root-record/paraId/start binding preparation, not an emission=None call that still reads ambient TLS. Consume borrowed names before their bindings drop. Keep emission-only declaration-length checks under their actual emission branch. |

All signatures above are proposed source factors, not existing available methods or a compiled borrow proof. They describe a preparation sequence, not six new public APIs. Document-to-text calls need only the minimum crate-private visibility on substantive owners. No new public type, trait, generic abstraction or file is required by this list. Steps1-5 and the local QName/paragraph policy extraction can be authored against frozen owners without adopting a new Body policy. They cannot legitimately claim final root-to-paragraph context compatibility until the next section is satisfied.

Keep old writer adapters behaviorally complete during extraction. The discovery-only omission is at the new terminal, not a property writer change. Leave paragraph_properties.rs and its subwriters untouched. Keep properties in the actual model and eligibility domain, with no substitute property graph or properties=None restriction. Property-local bindings are not sibling Field destination declarations (plan1120-1124).

### Current concrete context and signatures

# Q495 private context argument correction

Normal author remediation of the single strict argument-count defect in `.claude/reviews/F-X362-q443-source-factoring-contract-pass-2.md:13`. ACK current sole F362b25f72f9 and its Q495 progress tail. Original Q494 HND/CONTRACT/PINS and ab76 remain immutable. This correction changes argument grouping only. The Q494 branch, Result, storage, lazy evaluation and ownership contract remains controlling wherever not explicitly replaced below. It supplies no source lease, compiled signature or approval of the unchanged factors.

## Concrete grouping

```rust
struct ParagraphStartContext<'ctx> {
    destination: &'ctx EmittedBindingSnapshot,
    omission_guarantees: u8,
    late_w14: bool,
}
```

This private concrete record groups the three existing selected namespace operands. It owns only two primitive values and borrows the actual snapshot. Construct directly at the actual writer or uninstalled-plan owner, with no builder, allocation, constructor wrapper, TLS capture inside the record, method forwarding or public carrier. The snapshot owns its existing Rc chain and must outlive this record and every synchronous consumer. The record is not returned, stored in model/Source/read facts or carried over an operation boundary.

The meanings remain separate: destination selects actual effective binding context, omission_guarantees are resolved r/mc/wp bits for retained attribute omission, and late_w14 is the inherited fallback used only when no effective w14 declaration exists. A foreign effective w14 defeats fallback. The distinct frame omission_policy is NOT part of this record, nor equal to omission_guarantees. Role, actual Source context, replacement selector, real emission and actual paragraph paraId remain separate ordinary operands. No fields represent authority, freshness, history, quota, Source role or new credit.

## Complete revised callables

Replace the three eight-input declarations from Q494 by:

```rust
impl CT_P {
    fn prepare_xml_start_at<'em>(
        &self,
        para_id: Option<&str>,
        role: XmlWriteRole,
        source_context: Option<&[(&str, &str)]>,
        context: &ParagraphStartContext<'_>,
        emission: Option<&'em FieldXmlEmission>,
    ) -> Result<(
        FieldXmlStart<'em, 'static>,
        Option<(String, Vec<(String, String)>)>,
    )>;
}

fn push_root_attribute_record_at(
    target: &mut BytesStart<'_>,
    raw: &[u8],
    replaced: Option<(&str, &str)>,
    role: XmlWriteRole,
    emission: Option<&FieldXmlEmission>,
    context: &ParagraphStartContext<'_>,
) -> Result<()>;

fn merge_root_attributes_at(
    target: &mut BytesStart<'_>,
    input: &RootMergeInput<'_>,
    replaced: Option<(&str, &str)>,
    role: XmlWriteRole,
    emission: Option<&FieldXmlEmission>,
    context: &ParagraphStartContext<'_>,
) -> Result<()>;
```

Each has six inputs counting the method receiver. No suppression or new helper that merely unwraps the record is proposed. The CT_P body substantively constructs the actual start, selects its existing empty branch and processes real records/paraId/qualification. The record parser substantively parses its existing metadata record and passes the same context to the one merger. The merger substantively consumes omission_guarantees at its existing attribute leaf and destination/late_w14 at its existing lazy w14 leaf.

Exact affected method forms and direct consumers:

```rust
impl<'em, 'name> FieldXmlStart<'em, 'name> {
    fn root_record_at(
        &mut self, raw: &[u8], replaced: Option<(&str, &str)>,
        role: XmlWriteRole, context: &ParagraphStartContext<'_>,
    ) -> Result<()>;
}

impl RootAttributePlan {
    fn merge_run_root_at(
        &self, target: &mut FieldXmlStart<'_, '_>,
        original: &BytesStart<'_>, prefixes: &[String],
        role: XmlWriteRole, context: &ParagraphStartContext<'_>,
    ) -> Result<()>;
}
```

Both have at most six inputs counting self. root_record_at retains its actual parse/merge and successful reserved-length update. merge_run_root_at retains the complete existing decoded-attribute/resolver/canonical-piece work and calls the same merger with RootMergeInput::Plan, then updates reserved. The current corresponding owners are frozen b50 text.rs:5980-5988 and:1110-1230. No Plan branch may remain an ambient parallel merger. This grouping is justified by actual paragraph, encoded-record and decoded-plan consumers, not hypothetical future implementers.

The Q494 qualifier signatures need no grouping change and remain within seven inputs:

```rust
fn generated_word_start_at<'name>(
    start: BytesStart<'name>, original: &[String],
    role: XmlWriteRole, source_context: Option<&[(&str, &str)]>,
    destination: &EmittedBindingSnapshot,
    emission: Option<&FieldXmlEmission>,
) -> Result<(BytesStart<'name>, String)>;

fn needs_generated_word_binding_at(
    start: &BytesStart<'_>, destination: &EmittedBindingSnapshot,
) -> Result<bool>;
```

Paragraph preparation passes context.destination directly to these substantive owners. It does not create another qualifier or pass unused guarantee fields into the QName core. Existing snapshot guarantees_w14_name_at takes the explicit late fallback as in Q494 and is invoked by the merger only at its original conditional point. No eager resolution method on the context is added.

## Real adapters, lifetimes and order

Frozen text source is `.claude/scratch/F-X362-q454-read-effect-source-prep-20261121/prepared/text.rs`, SHA-256 b50bdbae0881079b6c43531067e58e607563a9dbd930aa33d868890cc233d03b.

| Existing owner | Concrete grouped use |
|---|---|
| CT_P.write_xml_core_in at22469-22523 | After existing Source reset and paragraph admission, own the real snapshot and primitive values, then borrow a directly constructed ParagraphStartContext into prepare_xml_start_at. No fallible query or flattened bindings at context construction. Old actual empty/start preparation stays in the shared body. |
| FieldXmlStart.root_record at5980 | Keep the existing public-to-crate method signature as the ordinary adapter. Capture actual ambient state without new fallible work and borrow a local context into root_record_at. Explicit paragraph preparation calls root_record_at with its supplied context instead. |
| push_root_attribute_record_in at1234 and plain push at984 | Preserve old record parser and earlier errors. The old adapter supplies actual context at the shared merge boundary. The explicit record owner passes its supplied context after the same parser. Both call the same substantive merger. |
| RootAttributePlan.merge_run_root at1110, direct merge at1228 | Preserve existing decoded-plan setup and all its errors before the merge. At the actual merge boundary an old adapter uses actual namespace operands, while the explicit form uses its borrowed context. Both deliver RootMergeInput::Plan to the one merger, with no new producer/parser. |
| Future terminal document-to-text call | Supply the genuine separately approved current uninstalled parent snapshot, resolved guarantee mask and inherited late fallback. Borrow only synchronously. No ambient reads or scope installation substitute for these inputs. Final Body policy and terminal integration remain unselected here. |

The old adapter names remain compatibility boundaries, not new forwarding constructs. Source extraction may consolidate their implementation directly, but must not add another fresh wrapper solely for argument shape. Every introduced substantive function above moves existing real code. Existing generated_word_start_in and binding-restoration adapters keep the old actual snapshot behavior.

Capturing the context does not resolve declarations or invoke guarantees_w14_name_at. The merger still evaluates old name/value/value-prefix prerequisites before the lazy w14 query at1444, and applies the guarantee bits only at the old1450 leaf. Source's early attribute branch, iterator/decoder, alias generation, reserve, copy and partial-error behavior remain unchanged. No query is moved before existing parser/plan errors.

Returned FieldXmlStart still retains only the real emission lifetime. Owned prefix and decoded declarations borrow neither context nor snapshot. The caller's child-context references borrow source_context and the returned local-declaration owners, exactly as Q494. Those owners survive scope/content work. Empty Publication still uses explicit restoration, not general qualification. Empty Source still qualifies normally. Full predicate, root-record -> paraId -> qualify -> own declarations -> caller child context -> scope/write order stays exact. The terminal installs nothing and invokes no sink writer. Distinct frame omission policy remains at its old scope-planning continuation.

## Preserved boundaries and next assessment

No full semantic redesign, property-domain cut, extra normalization/Source operation or changed allocation policy is selected. Real existing metadata storage and any future new fallible F362 metadata error owner remain explicit Q494/source gates. Future F353 composition stays conditional. Shared root/Body/paragraph context integration still requires the genuine selected Body owner, not the unapproved candidate or a bare-root assumption.

The next independent pass should assess this exact concrete grouping, all argument lists, direct Record/Plan consumers and synchronous owners. It need not redo clean factors or certify source/runtime. Future source must inventory actual adapter sites and demonstrate original Results, lazy queries, scope restoration, drop and emission behavior. No strict-build success or executed qualification is inferred from counting six arguments.

### Preserved substantive paragraph policy

# Q494 explicit paragraph-start contract

Normal contract remediation of D1 in `.claude/reviews/F-X362-q443-source-factoring-contract-pass-1.md:17`. Original ab76 packet and review stay immutable. ACK sole F362193f2166 and progress, which append Q494 without changing selected52f716 semantics. This closes a proposed local callable boundary, not implementation, type proof or final Body policy. I authored the earlier work list and this correction.

LT denotes `.claude/scratch/F-X362-q454-read-effect-source-prep-20261121/prepared/text.rs`, full b50bdbae hash in PINS. All proposed declarations below remain private within text.rs, except the minimum crate-private substantive paragraph entry needed by the document terminal. No new public API, file, serializer or owned permission is proposed. The other five factors and checked QName arithmetic are not reassessed.

## 1. Paragraph entry and actual returned owners

Proposed associated CT_P method:

The current exact paragraph signature and return are the six-input Q495 declaration above.

This moves actual LT22474-22504 start preparation, not paragraph admission, scope installation, content or writing. The tuple's None means the actual existing empty-paragraph branch. Some owns the selected closing prefix and the actual decoded local namespace declarations obtained by raw_namespace_declarations at LT22504. This is a structural branch result, not eligibility or Source authority.

The returned FieldXmlStart owns the same real start-tag buffer already used by the writer, initially the static literal w:p. Its only retained reference is emission with lifetime 'em. Root-record attribute pushes copy into that start, not borrow the input record or para_id. Qualification's generated names are installed by set_name, which owns the replacement bytes. The returned String and Vec own their data and do not borrow the start or paragraph. No references into a temporary snapshot, resolver or local Vec escape. The old start's reserved/prepaid fields and real emission pointer remain intact. This is one start-event producer, not a normalized document buffer or extra serialization.

The method deliberately does not return a prebuilt child-context Vec, installed scope or planned frame. Returning those eagerly would move their allocations/Results before the old locations. The caller builds the child-context reference Vec from source_context and the returned owned declarations at the old LT22505-22509 point. Both owners remain live across content emission. It calls the already proposed scope planner at LT22510's position, and only then the existing writer installs and writes. The terminal can consume the same local declarations and plan a frame without installing it. None never performs a child-context allocation, child-scope plan, scope installation or content traversal.

## 2. Explicit shared root-record merge

Proposed substantive existing-owner replacement signatures:

The current exact Record and Plan merger signatures are the six-input Q495 declarations above.

Move the existing record parser LT1234-1268 unchanged into the first owner and substantive merger LT1270-1505 into the second. The paragraph calls this owner through a local `FieldXmlStart::root_record_at` method with the same explicit ParagraphStartContext above. That method still updates reserved from the actual resulting start after successful merge, as LT5980-5988 does. Failure leaves exactly the real partially built start owned by its caller until drop. No map is inferred from header equality and no new parse is added.

The merger keeps the same Source early branch, existing HashSet, producer-prefix selection, attribute iterator/decode/reserve/push sequence and replaced-attribute filtering. Replace only LT1444's ambient w14 query and LT1450's ROOT_BINDINGS load. omission_guarantees are the actual already resolved r/mc/wp guarantee bits used by that old leaf, not merely the frame's omission_policy. The latter is a different input to the existing scope planner and must not be substituted here. All other semantic errors and old emission reserves remain at the same branches.

For w14 use a private substantive snapshot query `guarantees_w14_name_at(&self, late_w14: bool) -> bool`. It runs the same `bindings()` resolution as LT520-537: a present effective w14 binding decides first, including a foreign binding that defeats fallback. Only when absent does the supplied inherited late_w14 fallback decide. The writer obtains that fallback from the same captured frame chain's existing late_w14 fields. The terminal obtains it from its genuine uninstalled current-owner plan. Do not set it true merely because para_id is present. Preserve lazy invocation at the old attribute predicate after its existing name/value/value-prefix conditions, not an eager precomputed guarantee that moves allocation or work before earlier errors. The method reads no ambient state.

Existing ordinary adapters retain their old signatures and obtain real ambient inputs synchronously before delegating, without extra fallible preparation. Actual direct merger callers are the RootAttributePlan application at LT1228 and raw record at LT1257. Existing push_root_attribute_record at LT984 and FieldXmlStart.root_record at LT5986 remain old adapters. Their parser/plan work and Source branch stay in place. A shared merger requires reconciling both Record and Plan inputs, not adding a paragraph-only parallel algorithm. Their snapshot and guarantee capture must not introduce fallible work before earlier parsing/plan errors.

## 3. Explicit shared QName and empty binding restoration

Proposed substantive replacement beneath the existing generated_word_start_in:

```rust
fn generated_word_start_at<'name>(
    start: BytesStart<'name>, original: &[String],
    role: XmlWriteRole, source_context: Option<&[(&str, &str)]>,
    destination: &EmittedBindingSnapshot,
    emission: Option<&FieldXmlEmission>,
) -> Result<(BytesStart<'name>, String)>;
```

This owns exactly LT686-727 after replacing only the snapshot acquisition by the explicit destination. Source still starts with actual source_context or field_scope_bindings(original). Publication still starts with destination.bindings(). Actual retained local declarations overlay afterward. Preserve generated_word_name, UTF8/checked lengths, conditional real emission reserves, render/set_name/declaration append and prefix Result order. Keep the old generated_word_start_in adapter at the existing entry, capturing its actual emitted snapshot and delegating once. Its existing generic callers keep their behavior. The proposed local `FieldXmlStart::qualify_at` uses the same mem::replace/reserved update as LT5909-5920, calling this substantive owner. It is not a second QName selector.

Empty Publication requires a second explicit dependency: replace LT737-741's `needs_generated_word_binding` core by `needs_generated_word_binding_at(start: &BytesStart<'_>, destination: &EmittedBindingSnapshot) -> Result<bool>`. Keep the old adapter. The new core parses the same local declarations and checks the supplied snapshot's existing has_foreign_word_binding. `FieldXmlStart::restore_word_binding_at` uses that core and its existing push, preserving the actual reserve and Result. An empty Publication must NOT call the general qualification branch: that would change its namespace policy, prefix selection and errors.

## 4. Exact branch, scope and error sequence

The existing write_xml_core_in retains its Source-only root_binding_scope(0), then actual Paragraph admission at LT22470-22471. Only afterward does it obtain the explicit current destination snapshot, omission guarantee bits and inherited late fallback for the new method. These captures read existing state, with no parsing, allocation-bearing flattened binding construction or validation added before the old start allocation. There is no reentrant writer callback in this interval. Source reset therefore still supplies zero old root guarantees and the reset emitted context. Source_context remains the actual caller-supplied source meaning.

Within prepare_xml_start_at preserve the full existing empty predicate, including properties, equations, comments, bookmarks, hyperlinks, extras, controls and revisions. Do not replace it by only run emptiness or the terminal's scalar class.

- Empty: FieldXmlStart::new -> Source qualify_at OR Publication restore_word_binding_at -> return start/None. The existing writer immediately calls start.write(writer, true) and returns. It does not compute the nonempty declarations, create a child scope or enter properties/content. The terminal consumes the semantic Result without writing the event.
- Nonempty: FieldXmlStart::new -> iterate existing extra_xml in order and apply only actual root records, with the same paraId replacement selector -> push authored w14:paraId if supplied -> qualify_at -> raw_namespace_declarations -> return start/Some(prefix, declarations). No earlier paraId or qualifier is permitted.
- Existing writer continuation: build actual child-context reference Vec in the old order -> plan child scope from the actual start with replace=false/late_w14=false and the actual inherited scope omission policy -> install once -> start.write(writer, false) -> actual content (including unchanged property writer) -> existing selected-prefix end event. Keep the scope guard alive through that same continuation and restore it on return/error/unwind.

Scope inheritance's policy is not the merger guarantee mask. The existing emitted_binding_scope adapter still resolves policy from its actual frame or old ROOT_BINDINGS fallback at LT416-424. The terminal supplies the policy from the same genuine uninstalled frame. This correction adds no new scope or QName policy and does not redo the clean scope/arithmetic factors.

For the terminal, start creation/root merging/paraId/qualification/declaration parsing remain real metadata work with their actual errors. It neither calls start.write nor emits a closing tag. It plans the child frame at the corresponding point without installing prospective TLS. Its full pPr domain is unchanged, while the selected property-only publication operation remains omitted. It must not invoke content or a sink to obtain this plan.

## 5. Ownership, storage and remaining boundary

The explicit destination is borrowed only synchronously. Returned start/Strings/declarations are owned and independently droppable. Child-context references borrow the caller's source_context and returned declarations, so declarations outlive content. A resulting uninstalled frame owns its existing local strings/Rc chain and can survive dropping the start, but creates no Source or permission. The actual parent snapshot remains live until any references derived from it are consumed. In the terminal, all these plans and real read-output lease owners drop before mapped discovery borrows the operation again.

Real storage includes the existing start buffer and attribute growth, merge sets/producer aliases, qualifier strings/binding Vec, decoded local declarations, child-context references and planned frame. No zero-allocation or same-operation funding is inferred. Preserve existing allocation behavior during extraction. Any newly selected fallible metadata policy must name F362's actual reserve/overflow Result owner before source approval, not fabricate a Pending API or swallow failure as None. The currently mandatory Source/Field/root/map errors stay mandatory. Future actual F353 metadata remains conditional composition.

The local callable is preparable independently of final Body selection. Final terminal use still requires the separately selected genuine current document/Body/paragraph parent inputs. The Q492 candidate is not adopted by this note. No bare-Body assumption, old-prefix graft, properties=None cut or posthoc currentness proof follows.

## 6. Focused source and qualification requirements

A future source packet must show one shared merger for Record/Plan, one shared qualifier and explicit empty restoration, old adapter call census and the exact prepare_xml_start_at return lifetime. Protect root-record/paraId ordering, all empty-predicate terms, old generic Source/Publication behavior and property writers. Meaningful controls include foreign w/w14 and r/mc/wp declarations, real paraId replacement, multiple root records, decoded/encoded record paths, malformed records, empty Source versus Publication and actual reached emission refusal. Preserve original results/held state and compare explicit context with the old actual writer context. New terminal property omission and Body integration need separate selected controls later. None of these tests or source/type facts were executed here.

This is only the finite Q494 callability correction. It does not repeat or approve clean factors1-5, implement the terminal, select a new Body/storage policy or close SourceReady, funding, hard202, Native or formal/final gates.

## Q-S961-INT-496, preserve read-input container lifetime

During source preparation the author identifies a concrete mismatch in factor1: returning only output and lease would drop helper-local texts/raws/fields before the writer continuation. Existing source_model_document_from_read keeps those three containers through writing, extraction, explicit lease drop, Source construction and later admission, until its scope exits. See frozen admission-observation prepared/document.rs:6978 through:7040 and text.rs:4562 through:4593. The lease copies owned or numeric companion facts, so no dangling authority is inferred, but the selected preservation of actual drop and overlapping storage schedule is not satisfied by early helper-local drop. This is a proposed extraction defect, not an executed failure.

Adopt INT remediation: retain the three original containers in the ordinary caller scope and have the substantive helper populate borrowed mutable containers while performing its existing map resolution, field origin registration and output/lease preparation. Specify actual current versus frozen reference lifetimes, exact six-input argument shape and construction/drop order. An initially empty fields container must add no allocation, semantic check or changed Result before its original population point. Preserve old owned elements and their final drop ordering without a new Source, keeper token, forwarding wrapper, public API, quota or unselected early-drop optimization. Independent finite assessment precedes replacing factor1 in the selected contract. Other source factors may continue unchanged, but factor1 remains untouched until this boundary is settled.

## Selected exact Q496 caller-retained input lifetime correction

INT fully read HND/full CONTRACT/PINS and authenticated all six pins. Adopt independent Q496 contractpass1 zero defects, smells and nitpicks at .claude/reviews/F-X362-q496-read-input-lifetime-contract-pass-1.md, fully read. Select the exact six-input helper and caller-retained container policy below. The selected factor1 table above now uses this corrected argument shape. Its substantive writer tail, effects, errors and old container lifetime stay unchanged. Supporting authoring-epoch statements below retain their provenance, not a continued prohibition on this now-selected factor1 preparation. Other selected source factors remain unchanged. Actual source, compiler, strict and behavior evidence still precedes any source qualification or formal credit.

# Q496 caller-owned returned-input containers

Normal supporting contract correction. ACK sole F362f1cd47e6 and Q496 progress. Factor1 in the active source packet remains untouched until independent assessment and Root selection. Other selected pure factors continue separately. This corrects a concrete temporary-container drop mismatch, not an authority failure or an executed Rust result.

LD is `.claude/scratch/F-X362-q443-admission-observation-source-prep-20261121/prepared/document.rs` (ff402221). LT is `.claude/scratch/F-X362-q454-read-effect-source-prep-20261121/prepared/text.rs` (b50bdbae). PINS records full images. Existing enclosing operation impl retains its existing frozen lifetime 'a. Current document references have independent 'current lifetime. The mutable operation loan returned by the lease has 'op lifetime.

## Exact substantive signature

```rust
fn prepare_read_document_output_from_facts<'op, 'current>(
    &'op mut self,
    document: &'current CT_Document,
    reads: &ReturnedWordRead,
    texts: &mut Vec<(&'current crate::text::CT_Text, crate::text::TemplateWordEvent)>,
    raws: &mut Vec<(&'current [u8], WordSourceMap)>,
    fields: &mut Vec<(&'current crate::text::Field, &'a crate::text::Field)>,
) -> Result<(
    crate::text::NormalizedWordOutput,
    crate::text::TemplateWordWriterLease<'op>,
)>;
```

There are six inputs counting self. The existing concrete types are not new generic abstractions. Actual returned_block_inputs at LD5675-5681 returns the current text/raw element types above. Actual template_model_field_origins at LD6591-6595 returns current/frozen Field pairs with frozen 'a. Actual template_read_source_output at LT4562-4567 returns output plus a work-borrowing lease, without borrowing its text/raw/Field input slices in that returned type.

The mutable container loans are ordinary short elided loans, not 'op or 'current loans. Reads is borrowed independently of the operation and containers. The helper never returns a reference to a local vector, its elements, reads or document. Only the output and existing lease are returned. The lease borrows operation work, not the mutable vectors. No new owner carrier or keeper token is needed.

## Caller declaration and helper body

Keep actual source_model_document_from_read checks at LD6970-6977: check_source -> document.validate_resource_limits -> real Source read_facts mutex -> successful-read Option error. The real guard remains held over the same entire old function interval, with no release/reacquire.

The ordinary caller then declares, in this exact order:

```rust
let mut texts = Vec::new();
let mut raws = Vec::new();
let mut fields = Vec::new();
let (output, lease) = self.prepare_read_document_output_from_facts(
    document, reads, &mut texts, &mut raws, &mut fields,
)?;
```

The first two declarations are the original LD6978-6979 owners. The third only constructs an empty Vec, with no allocation, origin traversal, validation, query or Result. It preserves the eventual reverse local drop order fields -> raws -> texts. Do not use with_capacity, populate fields early or add an emptiness assertion/check in the helper.

Move LD6980-6996 substantive work into the helper. Iterate reads.body in its existing order. Resolve the same current document slot and returned_body_owner. Call returned_block_inputs once at each actual owner, then texts.extend followed by raws.extend with the actual child vectors. At the original Field-origin point use:

```rust
*fields = self.template_model_field_origins(
    vec![WordOwner::Body(&document.body)], &[],
);
self.register_template_model_fields(
    vec![WordOwner::Body(&document.body)], fields,
)?;
self.field_work.template_read_source_output(texts, raws, fields)
```

Replacing the caller's still-empty fields Vec adds no allocation or meaningful element destruction. The actual origin producer, its temporary pending/selected storage, registration and lease preparation remain at their old points. No extend-from-clone, reconstructed origin pairs, additional field traversal or refreshed preparation is allowed. The helper is substantive population and registration work, not a forwarding wrapper.

## Success, error and drop schedule

The caller keeps its existing continuation verbatim after the helper: construct Writer(output), write_part_contents with lease.work, extract into_word_parts, explicit drop(lease), construct actual Source, declare_source_w14_on_root, conditional actual admission, return. The three caller containers remain in that lexical scope through every step, including later Source/admission errors. Do not add explicit early drops, move them into the output, leak or forget them.

On a body-resolution or returned-input failure, texts/raws contain exactly the old reached prefix. The fields Vec is still empty and only adds a no-element local drop. On Field registration failure, the actual fields container and already populated texts/raws drop at caller scope exit in their original relative order. If template_read_source_output fails after an existing capture side effect, its existing behavior remains the owner of that effect and error. No cleanup retry or renewed operation is added. Child temporary vectors inside each loop iteration retain their existing local move/drop sequence.

After successful output creation, its capture contains the actual owned/numeric companion records copied by LT4562-4593. This explains why the short input loans are sufficient, but does not authorize early dropping the actual containers: they remain held to preserve the selected overlapping-storage and drop schedule. No same-operation funding, changed peak or allocator guarantee is inferred.

Future terminal use must own its actual input containers for its selected synchronous preparation interval too. That future caller is not implemented here. No fourth API, Native consumer, Body policy, property writer, new fallible metadata policy, Source/Original grant or allowance change is selected.

## Required source proof

The revised source packet must preserve the old writer tail byte-for-byte, show the three declarations and actual replacement assignment, inventory the sole ordinary caller and exact borrowed types, and retain all old test bodies. Additive parity controls can inspect actual emitted bytes, source events, held input and lease restoration at genuine existing errors. Source/type qualification remains necessary: the signature is a concrete proposal, not a claim that Rust was run. Any contrary borrow or owner boundary returns to Root without changing this selected behavior.

## Q-S961-INT-498, actual parity-test plan ownership compile error

Actual all-targets lower/layout/Native check70739/d968b9 exits101 on the sealed shared-factor source. Its single primary E0382 reports use of moved RootAttributePlan at prepared text.rs:52062: the new parity test calls consuming emit_in at:52060, then borrows that moved plan for merge_run_root. The failure-note is not another finding. No test executable or semantic body was produced, and this compiler failure is not an intended RED. Production ownership APIs and old test bodies remain unchanged.

Adopt INT remediation: keep the borrowed actual plan used by the decoded ordinary/explicit merge controls, and produce the encoded record from a second genuine RootAttributePlan::read of the same actual element/bindings. Both consumers retain their real ownership contracts. Change only this new test setup, with its input and every assertion unchanged. Do not implement Clone/Copy, alter emit_in ownership, add an extra production parse or fake a producer. A separate frozen revision and independent changed-source assessment precede another actual check. The original source20 and failed check epoch remain immutable.

## Q-S961-INT-499 to Q-S961-INT-503, actual strict helper and observation findings

After the Q498 repair, actual all-targets check39779/27dad9 passes with zero diagnostics. Actual lower all-targets strict Clippy82788/3c8d72 exits101, with seven emissions representing five distinct primaries below. The failure is strict feedback, not semantic RED, and no attribution of every finding to the newest edits is made. Raw diagnostics and unique primaries remain at .claude/scratch/F-X362-q498-test-plan-ownership-run-20261121.

| Remediation substory | Actual primary source | Lint |
| --- | --- | --- |
| Q-S961-INT-499 | crates/rdocx-oxml/src/text.rs:22600 | clippy::type_complexity |
| Q-S961-INT-500 | crates/rdocx-oxml/src/text.rs:24129 | clippy::type_complexity |
| Q-S961-INT-501 | crates/rdocx-oxml/src/document.rs:15198 | clippy::err_expect |
| Q-S961-INT-502 | crates/rdocx-oxml/src/document.rs:15489 | clippy::err_expect |
| Q-S961-INT-503 | crates/rdocx-oxml/src/document.rs:15598 | clippy::err_expect |

Adopt INT remediation: two narrow private transparent aliases name the already selected optional paragraph prefix/declaration result and Field prefix guard/context tuple. Preserve their exact expanded types, borrow lifetimes, guard order, None/Some meaning and actual helper/ordinary caller work. No new wrapper, public API, generic type framework, allocation, variant, Source or suppression. For the three err_expect sites, use expect_err on those actual existing Debug success types with the same message. Leave counterpart non-Debug result unwrapping unchanged. Preserve actual Err identity, inputs, observer diagnostics and every assertion. No Debug/Clone/Copy implementation or production parse is introduced. Independent changed-source assessment and actual type/strict/affected body checks precede repair qualification. Old failed epochs and all unperformed semantic/final gates remain explicit.

## Q-S961-INT-505, actual empty Source test contradicts existing QName policy

Actual ordinary check87357/c6f972, strict77552/0b7a78 and lower compile2468/33b601 pass without diagnostics. Saved102 executes three new parity bodies successfully, then body04 fails at prepared text.rs:52146: actual w:p differs from expected z:p for Source bindings containing only z mapped to Word. The batch stops and seven selected bodies remain unrun. This is a new test expectation defect, not a demonstrated production prefix regression.

The unchanged pre-extraction generated_word_name at frozen before/text.rs:629-668 chooses canonical w when no foreign w binding is present, with a local declaration when w is absent. It chooses an existing alternative Word alias only if w is foreign. Adopt INT remediation: qualify that actual unchanged policy first in the test, keep the original z-only input and assert canonical w plus its actual Word declaration, then add a distinct foreign-w plus z-Word Source case that preserves the meaningful z:p alias assertion. Retain the real explicit-context versus unchanged ambient distinction, all earlier paragraph/property/paraId/held assertions and both empty-role branches. Do not change production selection to satisfy the incorrect expectation or merely delete the failed assertion. Preserve this exact first failed runtime, source-prove unchanged old selector and independently assess the strengthened test before recheck.

## Selected private Q443 currentness and container source factor

INT fully read the exact supporting contract5b96edf1 and independent currentness-shape contractpass1 with zero defects, smells and nitpicks. Select only its two private identity methods, shared substantive scalar-container predicate and exact replacements at the existing checker, preservation adapter and constructor owner fold. The following complete contract is incorporated for these private source boundaries. Its author-phase caveats remain historical provenance. No future terminal consumer is implemented in this prefix.

Permit one isolated two-existing-file private source feasibility candidate against qualified lower document2cb/text e66. Preserve old mismatch-before-lock, temporary facts-guard interval, root initial cardinality/per-owner Body true, Field flat-storage owner, registrations/order, existing assertions and diagnostics. No public API, new terminal, Source grant, new module, property/root/map/Body integration or formal claim. Full images/inverses/roster/caller and error/drop protection plus independent changed-source assessment precede any Root overlay or execution. Named future terminal joins and actual current Body integration remain stopped.

### Incorporated supporting boundary contract

# Q443 private currentness and scalar-container factoring contract

## Status and exact source

Normal supporting contract author phase only, no product-source lease or second sole plan. ACK sole F362f296a7026b93973e0dff05823b7defe6cdd1b8ab1da23ac838b56eb5f23efd41 and progress31a066ce2997735186d69699a3fe4eb91e8ee5cab56936875cda13552bfea16f. Read the adopted terminal-readiness CONTRACT4d190522 and independent terminal-composition pass1 zero. I authored adjacent earlier Q443 supporting analysis and F352 Body work, not Ruby's readiness packet or its independent assessment. Only this fresh HND/CONTRACT/PINS is written.

LD is the frozen source3 lower document.rs, SHA2cb59ffe7e0ca7dce6c28891a63a605ed5f57e0c30b1a6a999b7f776f47b3579. LT is source4 lower text.rs, SHAe66ad603a21d67740630e832f766ac14559e7ad8e40454b3b7918f099b21cfad. Both complete images match their actual saved103 INPUTS5567 rows. PINS contains exact paths and full hashes. No live source or target is consulted.

Scope is only private operation/installation comparison and the constructor/current direct Body/Paragraph/Run scalar-container predicate. The future fourth terminal, unchanged Field selector, resolved root guarantees, publication-scope assembly, mapped-length semantic guard and actual current Body integration remain unimplemented and separately stopped. No public API is selected here.

## Actual owners and why one combined locking helper is wrong

ScopedDocumentReadIdentity at LD5761 owns a Weak operation and Arc installation. ReturnedWordRead at LD5372 holds the actual optional installation and scalar class. The public document_read_identity_is_current at LD7738 first runs check_source, then compares operation Weak pointers, returning false BEFORE taking the read_facts mutex on mismatch. Only a matching operation reaches the lock at LD7750 and its optional installation Arc comparison.

Moving the lock before the operation comparison would change that existing early return and could expose a poisoned-lock panic that the old mismatch path never reached. Calling the public checker under a future already-held facts guard would relock the same mutex. Calling it before releasing/reacquiring facts would introduce another installation interval. None is selected.

The current preservation adapter at LD6806 has another existing operation/install comparison after prepare_template_field_from_read_observed completes. It short-circuits on no_write, then operation, then takes its existing temporary facts lock and tests installation/class. It does not certify the surrounding current document shape or unchanged Field value. The factoring must preserve this caller too, rather than create another subtly different comparison policy.

## Exact prospective private callables

In existing document.rs, add these two substantive private methods on the existing identity type:

```rust
impl ScopedDocumentReadIdentity {
    fn matches_operation(&self, operation: &std::sync::Arc<()>) -> bool;

    fn matches_installation(&self, reads: Option<&ReturnedWordRead>) -> bool;
}
```

matches_operation owns the existing Weak::ptr_eq against Arc::downgrade(operation). It does not upgrade the Weak, clone an installation, inspect Source, lock, validate a model or return Result. The temporary Weak has the same creation/drop cost as the old inline expression. matches_installation owns the existing reads.as_ref/document_installation/is_some_and Arc::ptr_eq comparison, over the borrowed optional installed facts. None or no installation returns false. It never acquires a mutex or manufactures a successful read. ReturnedWordRead remains module-private, and both methods remain private. No visibility or public signature changes are needed.

In existing text.rs, add one substantive crate-private predicate because the future current-path consumer is document-owned:

```rust
pub(crate) fn scalar_read_container_shape(
    owner: crate::document::WordOwner<'_>,
) -> bool;
```

Its complete policy is exactly:

- Body: content.len() == 1.
- Paragraph: runs.len() == 1 and hyperlinks, comment_ranges, bookmark_markers, extra_xml, content_controls, revisions, equations and rubies are empty.
- Run: alt_drawings, extra_xml and extra_xml_positions are empty, and content is exactly one Field OR exactly one Text.
- Every other owner: false.

These are the current constructor conditions at LT3144-3159, including the initial Body cardinality. Paragraph properties are unrestricted. Body sect_pr is unrestricted. No content eligibility restriction based on properties=None, root bytes, a historical fieldless snapshot, visible-text traversal or source substrings is introduced. The Field branch's existing flat_scalar_read_storage stays with Field in text.rs and is NOT moved into this container predicate. No new trait, generic, module, public type or wrapper is needed. All signatures have at most two arguments including self.

## Actual and proposed consumer placements

| Consumer | Exact placement and order |
| --- | --- |
| Existing public identity checker, LD7738 | check_source remains first. Call identity.matches_operation and return Ok(false) on mismatch before locking. Take the SAME existing read_facts lock once with the SAME poison message, then return Ok(identity.matches_installation(reads.as_ref())). Guard drops at the old function boundary. |
| Existing preservation adapter, LD6806 | Complete the actual old observed preparation and its errors first. Keep no_write as first eligibility term, then read.matches_operation. Keep the SAME existing temporary facts lock and as_ref/is_some_and closure. Inside that closure use read.matches_installation(Some(facts)) before the unchanged class.contains_current(current). No extra check_source, lock or earlier eligibility can bypass preparation. |
| Existing constructor publication completion, LT3123 | Keep collectors extraction/empty early return, pending/seen/delivered containers and ONE original owner walk. Initial scalar is scalar_output.is_some(), root is Body, then scalar_read_container_shape(root). Inside the current if scalar block retain Body => true and Field => field.flat_scalar_read_storage(), and use scalar_read_container_shape(owner) for Paragraph/Run/other kinds. Preserve all owner visits, delivered Field selection, publication joins and final one-delivered-Field requirement. |
| Proposed fourth-terminal qualification, LD module | Preserve check_source, current document resource admission, one read_facts guard and missing-read Err before supported-class decisions. Under that SAME guard compare read operation then installation with the two methods. Require complete_no_start_txbx_content == Some(true), select the actual direct current container path using the shared predicate, then require its actual Field be in the stored class via contains_current. No helper locks. No registration begins on declined qualification. |

Constructor Body => true inside the old loop is intentional: root cardinality was already checked at the original initial scalar frontier through the shared predicate. A scalar-qualified path cannot hide another Body behind a Run, because its Run action permits only the singleton Field/Text and its Field must retain flat storage. Do not insert a redundant second Body cardinality call or move the root test into a later owner iteration. This preserves the old constructor's predicate/evaluation frontier and avoids turning a nested Body name into eligibility. Original unsupported-owner false behavior remains.

The current-path selection itself can remain inline in the new terminal's qualification block. No new forwarding helper is required. First require the shared Body predicate, then borrow its sole actual BodyContent. Require Paragraph variant and the shared Paragraph predicate. Borrow its actual sole run and require the shared Run predicate. Finally require the run slice to be [RunContent::Field(field)], and call the real class.contains_current(field). A singleton Text is allowed by the historical constructor container policy but cannot yield the final delivered Field class. A sole Table/Control/RawXml is likewise not the selected direct Paragraph path.

The bounded selection performs no resource_children walk, HashSet, XML reader, AST scan, allocation, model clone or mutable access. It neither trusts a class minted before surrounding model edits nor creates a second container validator. The structural enum/slice matches establish actual references and the selected direct Field continuation. Every collection condition is owned by the one shared substantive predicate.

## Single guard, lifetimes and drops

The future terminal borrows source and document for its synchronous call. Its read_facts MutexGuard borrows only source and retains the actual Option<ReturnedWordRead>. A local &ReturnedWordRead comes from guard.as_ref() after the original missing-read error check. Passing Some(reads) to matches_installation creates only a borrowed Option, never an installation clone or second lock.

Body, Paragraph, Run and Field references come from the supplied CURRENT document. Their lifetimes are bounded by that immutable document borrow, independently from the facts guard. The container predicate accepts a Copy WordOwner carrying those references and returns bool, so no owner/guard/borrow escapes. The class contains_current call borrows the stored class under the facts guard. Its actual Weak upgrade/Arc pointer check and flat Field-storage work remain LT1859's operations, with their own temporary strong reference dropped there.

A future mutable operation-work lease still borrows self.field_work, not the Source facts guard or document. This permits the selected separate operation/current lifetimes and caller-owned texts/raws/fields. No proposed callable in this packet retains self, source, model or mutex borrow, or returns a guard. The facts guard remains held through the eventual selected synchronous interval, with the readiness packet's output/Field/lease drops still required before discovery. This packet supplies none of those later joins or guards.

The existing public checker retains its early mismatch return, one matching-path guard and normal Drop. The preservation adapter retains its old temporary guard lifetime within the same boolean expression, dropping before the existing return. Do not introduce a named adapter guard that lives across another paid operation or callback. No reentrant mutex, operation install, Arc installation copy, Weak historical snapshot, registry extension or hidden handle is added.

## Error and unsupported-state correspondence

The two identity methods and container predicate return plain bool and introduce no Result, new error, allocation failure or classification catch. The public checker retains check_source's actual Err and its existing lock-poison behavior at the same matching-operation frontier. Missing read remains false there, as before. The prospective terminal separately retains the ordinary source_model_document_from_read missing-read InvalidValue before qualification. An absent/stale installation after an actual read declines before preparation, without reclassifying a missing-read error.

Existing preservation work/errors remain before its eligibility, and no_write=false still avoids even the new operation helper. Constructor collection and publication errors/panic behavior remain in their actual existing owners. Extracted predicates perform only the same scalar/count/emptiness/variant checks. No Eq output comparison, preparer retry or old-source fallback is introduced.

contains_current is source membership plus CURRENT flat storage, not historical freshness, current value equality, unchanged selection, writer readiness or a prepaid Source. Public instruction/cache/flag/lock edits can preserve the same FieldSource and class while invalidating the separate actual unchanged Field branch. The container shape can also remain valid after such edits. That MUST NOT make the future terminal eligible by itself. Actual unchanged Parsed selection stays text-owned and remains an unimplemented mandatory check before any terminal preparation. A true installation/helper result must never be returned as a new preservation effect or Source token.

The source observation complete_no_start_txbx_content remains the constructor's actual qualified physical observation. This extraction does not mint that fact, replace it with a model scan or assume legacy/family records supply it. A class or true container predicate does not substitute for that independent requirement.

## Cost and protected scope

Existing constructor traversal, resource_children Vec creation, seen keys, delivered Field vector and publication collector joins are unchanged. The new predicate replaces the same constructor tests at their existing fronts. The terminal's direct selection adds bounded current reads: one Body cardinality, one Paragraph field set, one Run field set and actual enum/slice matches, followed by the existing class Weak/Arc and flat-storage checks. These are real new terminal work, not a grant or free historical proof. No second full model walk or new context/data copy is needed for this finite factor.

Prospective source scope is exactly existing lower document.rs and text.rs. The private identity methods have existing checker/preservation and proposed terminal consumers. The container predicate has existing constructor and proposed terminal consumers. No new Source/read installation, clone, allowance, quota, module/file/trait/generic or public API is proposed. Future source preparation must protect old constructor registration/order, operation mismatch-before-lock, public error identities, preservation effect ordering and all existing tests/diagnostics.

Before source selection, independent assessment should check these exact callable and ownership boundaries. Future source controls must use real operation/source/read identities, including wrong Source membership Err, foreign-operation identity false, superseded installation false, current identity true, legacy/family missing installation decline, actual direct container edits, replaced/dead FieldSource, singleton Text and public current cache/flag edits. No fake token/registry, poisoned-lock injection or fabricated Source fact is needed. The unchanged selector and complete terminal acceptance remain separate tests, not supplied by this packet.

## Explicit residual stop

This contract supplies only the private comparison and container-shape factor. Field unchanged selection, uninstalled resolved guarantees, current document/Body/paragraph root contexts, publication scope, distinct Field admissions/budgets, mapped-length guard, output/lease teardown and actual mapped discovery composition remain unimplemented. Frozen LD2cb has the separate current Body integration stop already acknowledged by the adopted readiness contract. F352 metadata/capture/accounting policy is not imported. No new terminal/API availability, SourceReady, Native custody, hard202, funding/provider/formal or final credit follows. End supporting author phase on sealing HND/CONTRACT/PINS for Root and a different independent assessor.

## Selected private Q443 resolved-guarantees source factor

INT fully read the exact contractcd07d556 and independent resolved-guarantees contractpass1 with zero defects, smells and nitpicks. Select one isolated existing text.rs private source feasibility prefix: substantive resolved_emitted_guarantees(scope: &[(&str, &str)], policy: u8) -> u8 contains only the existing three canonical binding membership fold and mask. Existing installer retains every original policy, Rc/guard, TLS assignment, snapshot, scope Vec, final bit installation and drop point. No frame-to-bits wrapper or temporary scope that drops early is selected. This exact two-input factor supersedes the prospective frame-to-u8 helper in historical readiness support.

Only the installer integration and meaningful genuine plan/guard parity controls are authorized in this prefix. The future uninstalled text consumer and full terminal/Body/Field/map joins remain unimplemented. Preserve all existing production paths and tests outside the exact fold extraction, with full source/inverse/roster/drop/error protection and an independent changed-source assessment before overlay/type/strict/affected execution. No new public API, metadata Result, Source/input/allowance or formal claim.

### Incorporated resolved-guarantees boundary contract

# Q443 resolved omission guarantee factor

## Scope and source boundary

Normal supporting read-only contract author phase, not an independent review or source implementation. ACK current sole F362 and progress, including its finite currentness/container prefix. LD and LT below identify prepared document8c034bb4 and text3dc5e053 under `.claude/scratch/F-X362-q443-currentness-shape-source-prep-20261121/prepared/crates/rdocx-oxml/src/`. PINS records complete identities.

I authored adjacent shared-factor, currentness and readiness support. This note does not independently recertify those source or runtime outcomes. Readiness contract4d190522:51-55 proposed a frame-to-u8 extraction. Replace only that prospective extraction with the caller-retained scope plus pure shared fold below. Frozen source remains unchanged. Root selection and a different independent assessment precede source work.

## Actual computation and retained storage

LT:503-523 currently performs these steps in order:

1. Copy the supplied frame's omission_policy, or zero for None.
2. Clone the previous EMITTED_BINDINGS Rc into the new RootBindingScope, capturing the old ROOT_BINDINGS bits.
3. Move the supplied frame into EMITTED_BINDINGS.
4. Clone that installed Rc into the local snapshot.
5. Obtain snapshot.bindings() into the caller's local scope Vec.
6. Compute exact canonical r/mc/wp presence bits from that scope, then mask by the captured policy.
7. Set ROOT_BINDINGS to the resolved bits and return the guard. The local scope Vec drops at this function's return, before its borrowed snapshot. The guard is moved to the caller.

Thus actual flattening is AFTER frame installation. Neither flattening nor the fold may move before that installation. A frame-to-u8 helper that internally creates and destroys the Vec would also shorten its old lifetime before step7. The minimal correction leaves BOTH original snapshot and scope declarations in their caller. No added owner record is necessary.

LT:587-602 walks local frames from current to parent, scans each local list in reverse and keeps the first occurrence of each prefix. It appends implicit canonical w only if absent. Its Vec borrows String slices from the snapshot's actual Rc chain and static strings for implicit w. It clones no namespace String. The scope Vec remains actual owned storage even though its elements borrow data.

The policy is not itself a guarantee. A permitted bit still requires matching effective canonical binding. LT:454-477 separately masks WP policy off for an actual replacing root with foreign wp. Late-w14 is separate effective-name policy at LT:556-573 and is not a fourth guarantee bit.

## Exact proposed private callable

Only existing lower text.rs is needed. This is a PROPOSED private definition, not an available API:

```rust
fn resolved_emitted_guarantees(scope: &[(&str, &str)], policy: u8) -> u8 {
    [
        ("r", crate::namespace::R_NS, ROOT_R_BINDING),
        ("mc", MC_NS, ROOT_MC_BINDING),
        ("wp", WP_NS, ROOT_WP_BINDING),
    ]
    .into_iter()
    .filter(|(prefix, namespace, _)| scope.contains(&(*prefix, *namespace)))
    .fold(0, |bits, (_, _, bit)| bits | bit)
        & policy
}
```

The function contains the exact existing substantive fold and mask, once. Its two inputs are the actual effective bindings and the matching frame's captured omission policy. It creates no Vec, String, Rc, record, iterator collection or Result. Iterator evaluation is the original expression. Its slice borrow lasts only through the call, and no borrowed reference escapes. No lifetime-bearing wrapper, extra type, trait, type generic, module, suppression or public surface is required.

The existing five-input plan_emitted_scope and one-input install_planned_emitted_scope retain their signatures. Planning still owns namespace parsing, root default-absence insertion, foreign-wp policy reduction, parent Rc selection and frame allocation at LT:444-478. This extraction does not duplicate or move those operations.

## Exact existing installer integration

Preserve the whole installer through the original scope declaration byte-for-byte, including its EARLY policy read, previous Rc clone, guard construction, TLS frame assignment, snapshot clone and Vec construction. Change only the original guarantees initializer:

```rust
let snapshot = emitted_bindings();
let scope = snapshot.bindings();
let guarantees = resolved_emitted_guarantees(&scope, policy);
ROOT_BINDINGS.with(|current| current.set(guarantees));
guard
```

The first two shown statements are existing statements, not new duplicate materialization. The scope local retains its old name, storage and lexical drop point. It stays alive through ROOT_BINDINGS.set and function return, then drops before snapshot. Do not inline bindings() into the new function argument, move scope into the helper, add explicit drop(scope), or replace scope with a temporary whose lifetime ends at the call. The old snapshot remains its String/Rc lifetime anchor. No extra snapshot or Rc clone is added.

The snapshot belongs to the frame just installed, with no intervening callback or mutation. The original early policy capture therefore applies to that same actual immutable frame. This source relationship needs no equality, pointer test, second getter or new lock. Do not move policy capture down or read fresh ambient policy instead.

Existing actual callers stay emitted_scope -> plan_emitted_scope -> install_planned_emitted_scope at LT:430-441, and install_emitted_scope -> install_planned_emitted_scope at LT:486-500. The latter retains its existing preceding frame construction. emitted_root_binding_scope, emitted_binding_scope, emitted_ancestor_scope and raw_root_binding_scope keep their old Results, admissions, parsing, replace flags and order. There is no outside-file caller adaptation.

## Prospective uninstalled semantic consumer

The second consumer is the text-owned synchronous Q443 semantic paragraph/root plan block in readiness4d190522:51-55. It remains UNIMPLEMENTED. Once that block has an actual immutable planned destination snapshot from the genuine selected root/body/paragraph planning chain, its local ownership is:

```rust
let policy = destination.0.as_ref().map_or(0, |frame| frame.omission_policy);
let scope = destination.bindings();
let guarantees = resolved_emitted_guarantees(&scope, policy);
let context = ParagraphStartContext {
    destination: &destination,
    omission_guarantees: guarantees,
    late_w14: destination.inherited_late_w14(),
};
```

Here destination is its OWNED local EmittedBindingSnapshot, already produced by the genuine existing plan_emitted_scope semantics. It is declared before scope and context. The private field access captures the policy of that same plan, once, with existing None=>0 meaning. No forwarding getter is required. scope borrows the destination Rc chain and stays in that enclosing block through the synchronous semantic merges. The context borrows destination, not scope. Its numeric bits come from the actual effective bindings of that same destination. No context or slice escapes the actual snapshot lifetime or enters read-installation/prepared-history storage.

The real semantic consumers remain six-input push_root_attribute_record_at and six-input RootAttributePlan::merge_run_root_at. ParagraphStartContext is at LT:528-534. LT:1548-1560 uses its omission_guarantees to omit only matching canonical r/mc/wp declarations. The existing installed adapters at LT:1170-1183 and LT:1313-1326 retain their actual ROOT_BINDINGS reads at their OLD points. They are not redirected through another flattening call in this factor.

The prospective uninstalled block obtains no facts by install_planned_emitted_scope, emitted_bindings or ROOT_BINDINGS. It uses its actual plan, actual bindings, the shared fold and separate inherited_late_w14. It must not eagerly call bindings_for or guarantees_w14_name merely to prepare context. Those have distinct lazy work, and the existing merger's conditional queries remain at their real short-circuit points. This is not a new ambient installation or a replacement paragraph serializer.

## Error, panic and drop compatibility

The shared fold returns u8, as its existing inline expression does. It introduces no metadata Allocation/Size error, Result catch, Pending, capacity check or fallible storage policy. No new parser, namespace decoder, callback, IO, formatting, lock or TLS access occurs in it. It performs the same three membership checks and AND in the same order.

For the installer, ROOT_BINDINGS is still unchanged until the final set. EMITTED_BINDINGS is still assigned before its original flattening allocation. If existing bindings work unwinds, the original locals and RootBindingScope unwind as before. RootBindingScope::drop at LT:605-610 restores ROOT_BINDINGS first and the former EMITTED_BINDINGS second. This proposal neither catches unwind nor promises recovery from allocator abort. RefCell borrow failures and earlier namespace parse Results retain their actual owners and ordering.

Successful ordinary return drops scope before snapshot. Installed frame Strings remain held by the actual installed Rc, and the returned guard holds the former Rc until normal Drop. The pure shared fold adds no owned storage or drop. The uninstalled block has no installed TLS guard and cannot claim the installer's rollback contract: its actual local Vec and immutable Rc chain simply drop normally without ambient mutation.

## Concrete work and storage bounds

Let L be local declaration pairs across the actual chain, H its frame count and U distinct effective prefixes. Existing bindings() examines the L pairs in the original frame/local order with its growing Vec prefix search. It retains at most U effective pairs plus one implicit w pair. Capacity growth remains actual Vec behavior, not a new exact allocator-byte or quota claim. The new fold examines that existing result for the same three canonical pairs, then applies policy.

The installer still creates exactly its original flattened Vec at the OLD point, with the original interval. The extraction adds no Vec, String, Rc, record, flattening pass or binding scan beyond the exact original fold. The helper's slice is a temporary borrow, not a copy or source credit. The original algorithm's actual cost remains visible, including its repeated prefix searches. No aggregate allocator, zero-work, peak-memory or funding guarantee follows.

A future uninstalled consumer performs its own real bindings() work at its semantic-plan owner. Its independent operation/resource admission is still due in the selected full terminal source and conditional F353 integration. It cannot reuse unrelated installed results, treat borrowed pairs as free input or run another resolver for comparison. There is no new Source, input, allowance or quota.

## Future finite qualification and remaining stops

Before source selection, independently assess this exact factor and caller retention. Later source preparation should protect all old bodies and add a genuine parity control comparing shared uninstalled bits with actual installed ROOT_BINDINGS for canonical r/mc/wp, policy subset/zero, absence, child shadowing, replacing foreign wp, nested restore and None snapshot. Keep unrelated ambient state demonstrably unchanged before installation. Demonstrate separate inherited late-w14 and foreign-w14 behavior. Use real plan_emitted_scope producers and normal guards, with no fabricated Source facts or panic/OOM injection. These are proposed controls, not executed evidence.

No current source callability stop exists for this finite text.rs extraction: its actual scope Vec, policy, installer and fold already exist. Full terminal use still stops on genuine current Body planning input, current Field/source/map/semantic qualification and real operation funding. F352 Body/Q493/Q504 candidates are not composed or approved here. This packet supplies no fourth method, terminal body, discovery call, Native integration, public API, Body policy or implementation availability. Saved106 evidence remains its finite existing epoch, not a pass for this proposal. End on sealing HND/CONTRACT/PINS for Root and a different independent assessor.

## Selected private Q443 Field publication-scope source factor

INT fully read Root-authored contract5543c4c4 and the actual independent publication-scope contractpass1 with zero defects, smells and nitpicks. Select its one-input private borrowed-pair Vec builder and only the existing paragraph run-loop initializer replacement. The helper owns canonical w plus ordered prefix replacement/appending. Keep the original snapshot and flattened Vec before properties, unconditional Source-role construction, all old run/foreign context statements, the whole following hyperlink overlay and every Field consumer/error/drop point.

Only existing text25f8e3ce is the private source baseline, with document8c034bb4 protected. Permit meaningful additive genuine plan/installed scope and actual writer controls, preserving every old body/assertion/diagnostic. Full images/inverses/roster/caller storage/error proof and independent changed-source assessment precede Root overlay/type/strict/affected execution. No future uninstalled consumer, public API, property suppression, Source grant, full terminal/Body/funding/provider/formal or final claim.

### Incorporated publication-scope boundary contract

# Q443 Field publication scope factor

Normal supporting author Root, not independent review or source lease. Read current sole F362d64f4737, readiness4d190522 and actual saved108 text25f8e3ce/document8c034. Existing installer/currentness factors and their actual finite tests do not qualify this new proposal. Only HND/CONTRACT/PINS are written.

## Actual owner

T is .claude/scratch/F-X362-q443-resolved-guarantees-source-prep-20261121/prepared/crates/rdocx-oxml/src/text.rs, SHA25f8e3cec3ca4c4b276af667c61a51b7b0ca38179b04ca20e772f880129523b4. T22736-22737 captures publication_snapshot and flattens publication_root_bindings BEFORE paragraph properties publication. Both locals remain owned by write_xml_content_mapped_in through its old synchronous interval. They must not move into a helper or be recomputed after properties.

At T22887-22891, every actual run iteration constructs canonical w then overlays those effective root pairs in order, removing prior entries for the same PREFIX and appending the current pair. URI equality does not deduplicate distinct prefixes. The following hyperlink-local overlay at T22892-22902 is a separate real continuation. Source role also constructs this vector before later conditional use. Do not make construction conditional on Publication or optimize away old Source-role work.

## Exact proposed private callable

Only existing text.rs, no new type, public API, module or generic reader. The lifetime expresses actual string borrows, not a new type abstraction.

```rust
fn field_publication_scope<'ctx>(
    root_bindings: &[(&'ctx str, &'ctx str)],
) -> Vec<(&'ctx str, &'ctx str)> {
    let mut publication_scope = vec![("w", crate::namespace::W_NS)];
    for &(prefix, namespace) in root_bindings {
        publication_scope.retain(|(known, _)| *known != prefix);
        publication_scope.push((prefix, namespace));
    }
    publication_scope
}
```

This owns exactly the existing substantive canonical seed and prefix overlay. It returns the actual owned Vec while borrowing the same snapshot strings. It does not clone a String, decode a QName, choose a Field source, resolve a namespace or return permission. Two lexical vector input orderings can produce different output ordering, so no map/sort/set replacement is permitted.

## Actual caller replacement

Replace ONLY T22887-22891 with:

```rust
let mut publication_scope = field_publication_scope(&publication_root_bindings);
```

Keep run_context construction, run_source_context, foreign_word_namespace and every previous statement in order. Keep the whole hyperlink overlay following that initializer byte-exact. Keep all Field span, published-run, ordinary-run and result-properties consumers at T22903-23019 unchanged, with the same conditional Publication slices, foreign binding values, work, Source and emission arguments.

The same caller retains publication_snapshot and publication_root_bindings at their original declarations before properties and for the original function interval. It owns publication_scope at the same run-loop frontier and drops it at the old loop/control-flow exit. The helper owns the Vec only while constructing it, then moves it back without an extra allocation or drop. No helper-local snapshot or flattened binding Vec is created. Hyperlink string references are appended later by the existing caller and remain borrowed from the same current Paragraph self for that synchronous interval.

Ordinary flow, field-span continue, shared-owner branches, writes and error propagation retain their exact existing boundaries. If existing Vec construction/growth aborts or unwinds, it occurs at the same initializer frontier with the same preexisting locals live. No new recoverable Result or allocation policy is selected. Existing paragraph extra-map alignment error remains at T22731 before snapshot capture. Properties publication is unchanged. This factor makes no claim about omitting those properties or their errors.

## Future consumer and limits

The second production consumer is the still UNIMPLEMENTED text-owned Q443 no-writer Field semantic block. It may call this same helper only with a genuine planned paragraph child scope's actual effective pairs, whose snapshot and flattened Vec it owns through the semantic preflight. It does not obtain scope from TLS installation, original Source XML, equal headers or a public Field getter. Its selected scalar class excludes hyperlinks, so no hypothetical hyperlink overlay is applied there. That restriction does not alter the existing general writer's hyperlink behavior.

No future call is implemented by this factor. Current Body/root/paragraph plan composition, actual unchanged-Field selection, source-map precedence and length validation, Field admission/budgets, output/lease teardown and mapped discovery remain separate unresolved joins. A returned scope Vec is not Source, history, current installation or funding authority. No new Source/input/allowance/grant/public API/metadata carrier is proposed.

## Work, storage and qualification

The existing canonical seed Vec allocation and each retain/push/growth happen once per same old run at the same point. The old caller's flattened Vec is borrowed, not moved or regenerated. No extra scope snapshot, Rc or namespace String copy is added. The pure construction performs the same prefix comparisons and order. Exact allocator capacity/peak or funding results are not inferred.

Future private source preparation must protect the complete old paragraph-content function outside the initializer, original snapshot/flattening/property/error order, all hyperlink mutation and Field consumer arguments, old test tails and diagnostics. A genuine producer control should compare an actual planned/installed effective scope with the same canonical-seed overlay and require expected ordered output for canonical w, foreign w, default and custom aliases. Include actual hyperlink-local publication or existing concrete hyperlink writer controls rather than applying that overlay inside the new helper. Planning must leave ambient state unchanged and normal guards restore it. Do not construct a fake Source/class or return an invented context.

Independent contract assessment precedes Root source selection. Actual type/strict/body qualification remains future work. Scope is a private one-file factoring prefix only. No full terminal/Body integration, SourceReady, funding/provider/formal or final credit follows.


## Q-S961-INT-515, actual retained-map test constructor

Register independent retained-map guard contract pass1 N1 as an S96.1 finding under F-X362. Defects 0, smells 0 and nitpicks 1. Adopt INT recommendation automatically: correct the absent retained_root_plan_at spelling to the actual retained_root_plan(raw, prefixes, destination, budget) returning Result<RetainedRootPlan>. The genuine published_field_root_plan_at alternative returns Result<Option<RetainedRootPlan>>. Preserve the first packet and review. The private map guard proposal otherwise keeps the exact old Result, diagnostic and pre-roots-empty position. Corrected supporting revision2 awaits independent pass2 before source selection. No formal status or source lease follows.


## Selected private retained-root map guard source prefix

INT fully read independent contract pass2 with zero defects, smells and nitpicks. Q-S961-INT-515 correction is adopted. Select only the private two-input substantive Result guard and exact old emitter replacement after plan destructuring and before roots-empty. Preserve exact error diagnostic and all old callers, validation, output, map, emission, allocation and drop order. Genuine real-plan controls must distinguish both empty and nonempty root-addition plans. Permit one isolated existing text.rs private source feasibility candidate, with no future terminal consumer or new public API. Full images, inverses, source protection and independent changed-source assessment precede Root overlay and execution. The full terminal and current Body composition remain pending.

### Incorporated retained-map guard contract

# Q443 retained-root map guard boundary

## Finite selection proposal

Normal Root supporting author contract. The current sole F36218600f83 and selected terminal composition readiness4d190522 require the existing semantic map-length check before roots-empty success. Current source-qualified publication factor text663bfc8c is the exact proposed baseline, with document8c034 protected. Actual publication runtime34 has seven passing controls and a separate assessment pending. This proposal does not certify that runtime or grant source readiness.

The existing source owner is text.rs30868-30888 emit_retained_roots_mapped_in. It first destructures the actual RetainedRootPlan, then checks an optional source map length against raw.len(), returning InvalidValue with the exact diagnostic retained root Word map length mismatch, before inspecting roots.is_empty(), cloning/word_only, emission budget, construction counter, output Vec, mapped construction or visitor work. The two actual outer callers are the mapped Field branch at23628 and emit_retained_roots_in at30864, which supplies None. No transport-final branch gets a new check through this proposal.

## Concrete private factor

Propose ONE private substantive Result guard in the existing text.rs:

```rust
fn validate_retained_root_map_length(
    raw_len: usize,
    source_map: Option<&crate::document::WordSourceMap>,
) -> Result<()>;
```

It owns exactly the old optional check, same map.len() != raw_len comparison and exact existing InvalidValue/String construction on mismatch. Otherwise returns Ok(()). No additional validation, map iteration, clone, allocation on success, namespace policy, budget or registry check. This is a substantive extracted invariant, not a forwarding wrapper, new module/type/trait/generic or public API.

The old emitter calls validate_retained_root_map_length(raw.len(), source_map)? at the exact old check point AFTER plan destructuring and BEFORE roots.is_empty(). Every other production statement remains byte exact. Existing map/source ownership and caller evaluations remain unchanged. In particular the valid map may be cloned at roots-empty exactly as before. The error remains the same ordinary OxmlError, not Source/input/resource/metadata failure. No Q514 observation policy is imported.

The future no-writer terminal can call this same guard only after its actual published_field_root_plan_at succeeds and the actual selected/supplied/retained map precedence has yielded its genuine borrowed map. That consumer remains unimplemented, so this prefix supplies no invented map or otherwise unavailable Body context. Actual current Body record composition, Field selection and terminal eligibility are separate.

## Genuine bounded controls

Add one meaningful test to the existing text.rs test module, without modifying any old assertion. Use real WordSourceMap::generated construction. Exercise absent map, exact map for nonempty bytes and exact map for zero bytes through the factor. For mismatch inspect the actual error variant and exact diagnostic. Then use real root plans from the existing retained_root_plan(raw, prefixes, destination, budget) -> Result<RetainedRootPlan> at text.rs30724 or published_field_root_plan_at(raw, field, publication_scope, destination) -> Result<Option<RetainedRootPlan>> at30682, with genuine raw inputs and bindings. A no-addition root plan and a real-addition root plan must both reject mismatched map before any output construction or emission budget change. Exact maps must preserve actual borrowed/owned bytes and real map lengths. Assert old FIELD_PUBLICATION_CONSTRUCTIONS at the actual thread-local owner if that existing test affordance is suitable. Do not synthesize a RetainedRootPlan with invented private fields merely to satisfy the new helper.

The author must inspect the actual real plan constructor signature before choosing a fixture. If the proposed test affordance cannot be reached using genuine owners, stop with the exact missing callable rather than inventing a fake plan/registry or forced error. No Source creation, map-pointer substitution, test-only product hook, arbitrary OOM or baseline update. Preserve old test tail and production except exact guard extraction/call.

## Proof and gate

Any source candidate needs complete before/prepared images, literal edits/inverses, expected5567 roster and protected document image, exact old-caller/error/order/drop proof, and an independent changed-source assessment before actual Root overlay. Only actual scoped check, strict, compile and meaningful affected cases qualify the finite prefix. No broad unaffected suite is selected. Keep previous source/runtime epochs immutable. This supporting proposal is not a second design plan, formal approval, Source lease, completed terminal or final acceptance. Root incorporates it into the sole plan only after independent assessment.


## Q-S961-INT-515 correction

Adopt independent N1 automatically. The actual constructor name and concrete signature above correct the absent retained_root_plan_at spelling in the first author packet. No substantive guard, test requirement or source permission changes. Preserve the first packet and review unchanged.


## Selected private unchanged parsed Field source prefix

INT fully read unchanged Field selector contract4fcd2ab3 and independent pass1 with zero defects, smells and nitpicks. Select one private same-module unchanged_parsed_field_source(&Field) -> Option<&[u8]> and only the old ordinary writer header replacement at its existing frontier. Keep the one canonical is_unchanged predicate and its real recursive/Vec work. Existing simple_field_source and ordered prepared branch stay byte-exact, preserving their distinct earlier form and owner choices. Permit meaningful genuine parsed/current mutation controls with exact source identity, no constructed original metadata. No future early terminal consumer, public raw getter or full Body composition is implemented. Full source protection and independent changed-source assessment precede overlay and actual scoped qualification.

### Incorporated unchanged Field selector contract

# Q443 unchanged parsed Field source selector

## Supporting finite proposal

Normal read-only supporting design, not a source lease. ACK sole F3621d78c68b and latest progress. Current frozen text10f05b2a contains the independently assessed Q515 prefix and Root reports actual overlay005956a6 across5567rows. That runtime lane is Root-owned and still active. This packet does not certify its execution. The proposed helper is internal to existing text.rs and no terminal or current Body integration is implemented.

The precise old selection is text.rs24560-24572 in write_field_with_result_properties. It first calls field.is_unchanged(), THEN matches the actual field.source as Parsed, borrows raw_xml and directly calls write_field_raw_output with the actual field and existing None map. This selection occurs AFTER begin_field_output_prefix at24188, source_context resolution, new-field emission setup and the complete ordered-result branch. The earlier prepared.is_unchanged branch at24204 belongs to normalized ordered-result handling and remains unchanged in this finite prefix.

## Exact private callable and old replacement

Propose one private, non-public free function in this SAME existing text.rs module, adjacent to the actual writer helpers:

```rust
fn unchanged_parsed_field_source(field: &Field) -> Option<&[u8]> {
    if field.is_unchanged()
        && let FieldSource::Parsed { raw_xml, .. } = field.source.as_ref()
    {
        Some(raw_xml.as_slice())
    } else {
        None
    }
}
```

The elided output lifetime is exactly the sole borrowed Field lifetime. Equivalent explicit signature is fn unchanged_parsed_field_source<'a>(field: &'a Field) -> Option<&'a [u8]>. Use the elided form. No pub, pub(crate), method exposure, public raw getter, new type/trait/module/generic framework, Arc clone, source mutation or callable parameter is needed. The returned slice borrows the real Field's actual parsed raw Vec. No comparison recovers source authority from equal bytes or an unrelated owner.

At24560 replace ONLY the old two-condition if header with if let Some(raw_xml) = unchanged_parsed_field_source(field). Preserve every byte of the body, raw output invocation, arguments, following rewrite/canonical fallbacks and every preceding statement. The helper owns the existing substantive eligibility-plus-parsed-selection decision. It delegates the entire unchanged predicate to the existing canonical Field::is_unchanged. It does not reproduce its logic or create a third validator.

The hypothetical future terminal eligibility site in this same module may use that exact selector BEFORE output registration only when the separately selected terminal contract actually closes. This packet supplies no such consumer. In that future path None means existing fallback/refusal selected by the complete terminal owner, never permission to silently skip a Field. Some is only a current preserved-source operand, not a Source, map, part, namespace-frame, output-budget or publication authorization. Calling it early will perform real unchanged-predicate work at an earlier frontier, so that future consumer must separately account for this evaluation rather than claim unchanged writer order globally.

## Existing simple-field owner has a different order

simple_field_source at17989-18002 already selects a single actual RunContent::Field, then matches FieldSource::Parsed WITH FieldForm::Simple, and only in that match guard calls field.is_unchanged(). It also returns the real word_prefixes needed by its callers. Its immediate downstream set_simple_field_source_in at18020-18028 uses those actual prefixes for a real parse and has resource checks before and after.

Do NOT replace that function with the new selector, call the new selector before its form match or reconstruct its prefix result. A naive rewrite would invoke is_unchanged on New/complex fields where the old form-first owner never did, and could add real recursion/allocation work or move its panic/abort frontier. Leave simple_field_source and every caller byte-exact. Both owners continue to rely on ONE canonical is_unchanged implementation, while retaining their genuinely different prior shape/form decisions. No extra shared wrapper or generic raw/prefix-returning struct is justified.

The ordered prepared branch24204 also remains unchanged. Factoring that second caller is unnecessary to select this smallest prefix and must not be smuggled into it. Its clone/normalize/current-owner/recursive return sequence is separate, including its use of prepared bytes with original field in the output call.

## Evaluation, error, allocation and drop correspondence

Field::is_unchanged at8327-8355 first rejects pending/changed ordered owners and mismatched actual normalized source span, then typed cache, then New source, then full instruction equality plus nested instruction source identity, cached-result equality and source_metadata_unchanged. Metadata at8357-8387 includes dirty/locked, original legacy form/result-published state and recursive actual cached child unchanged decisions. The new selector must invoke this once, in the exact old short-circuit order, before its own final Parsed match. No equality-only shortcut, raw/cached-text shortcut, field form restriction or current metadata reimplementation is acceptable.

The predicate is NOT promised allocation-free: source_content_metadata_unchanged invokes cached_fields_in_source_order and its real Vec/recursive work. Instruction equality/identity and ordered child checks retain their existing costs. The selector itself adds no buffer/Arc/String/Vec/map, lock, parser, QName resolution, writer event, operation registration, Source creation or reservation. It returns borrowed slice metadata. There is no new recoverable Result or metadata failure/error policy.

At the old writer replacement all existing prefix/guard declarations stay alive across the call. On Some, borrowed raw lives through the same synchronous write_field_raw_output and its existing errors. On None, the borrow ends before the unchanged old rewrite paths. Predicate recursion/allocation/panic/abort remain reached at the same old writer frontier with the same predecessor effects and owning guards. No temporary frame, owner, Vec or guard is newly retained by the result. This is source-level correspondence, not measured peak/capacity or physical funding evidence.

## Genuine proposed controls if source is later selected

Add a bounded test inside the existing text.rs tests module, with complete old test tail protected. Use genuine parse_paragraph and parsed_field at41263, or CT_P::from_xml_fragment_checked where appropriate. Never hand-construct FieldSource::Parsed or mutate its original_* fields to manufacture unchanged status. A clone of a genuinely parsed Field is permitted and must retain its actual source Arc. Tests inspect Some slice pointer/length/bytes against the actual parsed raw_xml only after a genuine parser result.

1. Actual unchanged simple PAGE with opaque attributes/spacing and cached7 returns its exact real parsed source slice. Actual unchanged complex begin/instruction/separate/result/end likewise returns preserved complex bytes. The selector is not limited to simple form. Field::new with equal instruction/cache text returns None because actual source is New. Missing/empty/nonfield/multicontent runs continue to produce None through unchanged simple_field_source controls.
2. Independently clone the genuine parsed baseline for each mutation. Change only cached_result to8, dirty, locked, instruction.raw spacing and separately semantic instruction via existing parse_field_instruction. Each must return None, keeping the held original Some with identical pointer/bytes and the changed clone's source Arc unchanged. Restore a scalar mutation to its original actual value and check the canonical predicate's current result rather than creating a monotonic dirty flag.
3. Use actual set_cached_runs with a genuine typed CT_R::new of the SAME original visible text. Some-to-None despite equal display proves typed state is respected. Keep the old typed writer/reopen controls, including typed_cache_replaces_simple_and_complex_results_without_losing_controls at48574, as meaningful affected continuations, not newly passed results.
4. Exercise metadata separately: on an actual parsed baseline, change legacy_result_published in the current Field test-visible model while preserving actual source and cache. It must reject under original metadata comparison. Use the genuine existing FORMDROPDOWN fixture45361-45375 and its public set_legacy_form_value(SelectedIndex(1)) for a real legacy mutation. Assert original Some, changed None, held source identity and actual unchanged original bytes. If isolating legacy metadata from changed display, restore only current cached_result to the actual original display and require continued rejection from real changed legacy form, without editing original stored metadata.
5. Preserve source identity discrimination in existing nested-instruction same-value replacement controls at42222 and nested cached owner controls48311. Genuine child mutation must reject even if the outer visible string is unchanged. Do not use a fake child or equal unrelated source as a surrogate. Pending ordered-owner controls remain required through real existing owner producers if this source prefix changes any such selected body. Otherwise preserve them untouched without manufacturing a new owner.

Tests should independently assert actual expected Some/None and storage identity, not merely equality with the same is_unchanged implementation. The held original and changed current model are distinct real model values. Do not claim Source scope/operation, writer behavior or final eligibility from direct selector controls alone.

Root may select actual unchanged complex-fields/raw-neighbor writer control43277, same-instruction nested source control42222, typed cache control48574 and existing legacy typed-value control45361 alongside the new selector cases after independent changed-source assessment. Preserve every original input/assertion and save/reopen sequence. Exact type/strict/affected-body checks remain future Root work. No running test, formatter or discovery is authorized by this proposal.

## Acceptance and remaining ownership

A future source candidate must carry full before/prepared text images, directional diffs, literal edits/inverses, complete old test tail and production restoration proof, exact callers/error/drop/cost protection and virtual actual5567rosters with protected document8c034. Independent source assessment must precede Root overlay. The currently active Root Q515 runtime is separate and immutable when sealed.

This finite selector can be specified concretely. Full terminal eligibility still needs genuine paragraph/Field currentness, scope/root plan, supplied/selected map precedence, early-read/error policy, future raw output placement and complete writer semantics. No early output-prefix installation or registration is selected here. Body, funding, provider, formal and final credit remain stopped. No new live/target/source/shared/held-tree or execution action occurred. Only HND/CONTRACT/PINS written, then this author phase ends for a different independent assessment.


## Q-S961-INT-516, incorporated contract prose gate

Register the two prose semicolons reported by scripts/prose_check.py after unchanged Field selector contract incorporation. Adopt INT correction automatically: replace those two punctuation marks with full stops in this sole tracked plan. Preserve the original supporting packet and independent contract review. This correction changes no signature, scope, test, error, lifecycle or source permission. The actual failing gate remains recorded, and the prose gate must pass after correction.


## Q-S961-INT-518, actual nested-cache source identity premise

Register the first actual unchanged-Field runtime failure at text.rs32293. Check, strict lint and compilation passed. The first two new bodies passed. The third reached a false Arc::ptr_eq between current.source and held original.source after the genuine cached_field_mut mutation. Earlier assertions in that body passed, including unchanged outer display, stable child owner identity and current selector None. The last five requested continuation bodies were not run.

Adopt INT recommendation automatically: trace the existing nested mutation and source publication ownership before changing code. Qualify actual current source identity and held original facts through their real copy-on-write owner. Correct an invalid new-test premise only when source proof establishes the existing intended behavior, preserving genuine changed-current rejection and held-original source assertions. Do not weaken existing tests or alter the canonical predicate to force pointer identity. No product regression or repaired result is inferred yet. Preserve the actual failed source, executable and logs unchanged.


## Selected Q518 nested-cache control correction

INT fully read diagnosis084dd105 and independent pass1 with zero defects, smells and nitpicks. The existing eager source fallback performs copy-on-write after a held Field clone even when parsed cached runs supplied the child. No violated production guarantee is established. Select only the new test's before-sharing and after-distinct-storage assertions, genuine preserved scalar IDs, raw/original facts and held-original checks. Preserve current changed-selector rejection, all earlier instruction-identity assertions, the first two tests and every old continuation. No production method or predicate change is selected. Full candidate protection and independent changed-source assessment precede execution. Saved111 remains a failed immutable epoch.


## Selected genuine current Body context contract

INT fully read current Body contract68b45429 and independent pass1 with zero defects, smells and nitpicks. Adopt its concrete Body operand design, using the actual F352 natural Start/Empty record producer and current CT_Body.root_attributes. The existing Body root_start becomes crate-visible with one optional borrowed ParagraphStartContext argument. Its three old Body callers pass None at their exact old positions. The future text-owned uninstalled prefix requires Some(actual document-root context), with no unavailable-context fallback to ambient state.

Only the existing context type and six-input explicit root-record core need crate visibility. Context fields remain text-private. The Body builder shares that substantive record merge and returns its actual owned opening. Some record presence, including a redundant record, selects the genuine Body scope plan. None directly reuses root context without another frame or flattening. Preserve frame policy separately from resolved omission bits, inherited late-w14, foreign bindings and all actual caller-owned frame, binding-vector and opening lifetimes.

The second document validation precedes actual root planning. Body admission precedes current Body record interpretation and scope planning. Current metadata replacement, deletion and malformed records retain their real effects, independently of unchanged Field eligibility. No Source XML rescan, TLS installation, extra serializer, raw getter, bare-Body assumption or metadata exclusion is selected.

This closes the bounded proposed phase4 operand design. S362 still lacks the genuine F352 Body field, read/copy/current transport and accounting provider. Source migration remains separately blocked on actual F352 Q493/Q504 and Native qualification. Do not import F352 wholesale or claim SourceReady, full terminal availability, second WHOLE currentness, funding/provider or final acceptance from this design.


## Selected complete callable composition design

INT fully read terminal callable contract3c34a765 and independent pass1 with zero defects, smells and nitpicks. Adopt its concrete two text-owned entries, qualify_scalar_read_terminal and six-input prepare_scalar_read_terminal_prefix, while preserving the existing public method signature. Shared eligibility and canonical unchanged checks precede paid registration. Retain the actual Source facts guard through mapped discovery without recursively locking it. Preserve caller-owned Q496 input vectors, actual output and lease, second document validation, current root and Body context, paragraph and Field semantic prefixes, real map and registry checks and reached errors. Drop output before lease, restore capture and release Field guards before discovery. Reached errors do not decline or fall back.

Literal-empty discovery still constructs and traverses its actual mapped walker before returning copied XML and cloned input maps. Preserve the real overlapping buffer lifetimes and actual Source input. Do not replace it with a writer-only prefix, skip the walker or infer free work from an empty placeholder list. This is an adopted algorithm design, with actual Body provider migration still blocked separately.

## Selected current Body internal record route

INT fully read Body read-output contract925a8b4f and independent pass1 with zero defects, smells and nitpicks. Adopt its zero-new-carrier route for this header semantic use. The natural Body capture producer creates an internal metadata record. Current CT_Body stores that record and the substantive root merger reads it directly to generate the Body opening. It is not a literal retained XML transcript and needs no invented raw map, returned-read slot or enrollment in frozen Word inputs. Keep existing ReturnedWordRead, WordBlockSourceMaps, Q496 preparation and actual raw registration signatures and inputs unchanged. Adding metadata to frozen membership would change source eligibility and is not selected.

Current replacement, deletion, redundant presence, malformed records and equal but separately owned clone storage still reach current semantic interpretation with their actual errors and frame policy. Preserve held original record and installation facts. Real capture, allocation, clone, parser and namespace work still require their actual accounting. This resolves the earlier read-transport design question for this narrow header route. Genuine Body field, initializer, Clone, equality, natural Start/Empty capture and explicit builder migration remain required, with F352 Q493/Q504 and Native qualification still blocking source integration. No SourceReady, funding, provider or formal completion follows.


## Adopted current Body provider readiness, 2026-11-29

Root adopts the separately registered F405 current Body provider after independent bounded component reviewff1df5c4. Keep F331/F363/F393 and require actual completed/integrated F405 for the current Body operand formerly referred to as the F352 shared foundation. This changes sequencing ownership, not the selected Body/currentness/clone/accounting contract. No absent field or private candidate becomes callable. Full F405 design and genuine LOCAL must qualify before migration. F362 still owes its own terminal/Source/work/caller and all final gates. Whole F352 keeps F339 and every original LOCAL. This plan remains draft.


## Current canonical contract closure, 2026-11-30

This is the governing prospective F-X362 contract for whole-design assessment. It consolidates the selected inventory carrier, current read identity, one-read/one-move preparation continuity and Q442/Q443 discovery-only terminal. It preserves A1-A12, B1-B4, all18 original criteria and the hard physical202/SAMEreaderArc/factory0/Ok0 requirement. It creates no implementation or qualification evidence and leaves the status draft. Earlier scratch-only source authorizations are not current source leases. Earlier clauses requiring prototype execution or actual prerequisite LOCAL before DESIGN approval are superseded by the workflow's contract ordering. Design can be approved after a different clean whole-contract assessment against approved predecessor contracts. CLAIM still requires actual completed/integrated formal predecessors and a genuine current-Base LOCAL contract.

### Current source and approved contract boundary

| Input | Current identity or disposition |
|---|---|
| `crates/rdocx/src/document.rs` | `a166573a7d84cc941e104134be06debcff119e40824405c992c676090c5fe9c3` |
| `crates/rdocx/src/template.rs` | `834296765de6d9c008f99ba7d63db421a23c8de39bb35224d1e88f3a2e996ca6` |
| `crates/rdocx/src/field.rs` | `9a7d8f62a7f60b2b9bd05ee80172ddf8ab22faf6fccf3fea8b2d5ff63e73f397` |
| `crates/rdocx-oxml/src/document.rs` | `05b310c80bf75078136dcf463375ef958cba03d878821a8ab7e44a5470e4440c` |
| `crates/rdocx-oxml/src/text.rs` | `558c79bbf65cfecd54078bdc00c4ded850126a9eece325d6ce47264c28c3fb51` |
| `.claude/plans/F-X393-design.md` | `c663787d59dd2a1575cd6b2ccd44e245d5f1b4b07e48ff43ae564155e3dffabc` |
| `.claude/plans/F-X405-design.md` | `273166982bd7fa951cf84294b2ed81a013090069c2b2d7966138abf12e5b5c0b` |

F-X331 and F-X363 are completed providers. F-X393 and F-X405 have approved sole design contracts. The former is in-progress and the latter pending in the current delivery rows. Their absence from current integrated source prevents claim and provider qualification, not completion of this design. Formal dependencies remain F331/F363/F393/F405. F353 consumes actual eventual F362 and is not an inverse dependency or a prerequisite for base F362 LOCAL. Its new metadata/outcome policies are composed only when that real provider is introduced later.

Current Native document.rs20780/20796 still separately compose/finish inventory bytes and compose retained Source. Program construction at20904/20905,20937/20938,21057,21067/21068 and21082 still stores actual raw vectors. Current template.rs40-49 and61-74 keep the original Program/raw/Source and Item/raw members. The four lower APIs/two opaque types and terminal factors below are proposed additions, not current callables. CT_Body at lower document.rs14532 still has no root_attributes. The similarly named root_start at15828 is not the prospective contextual Body API. No private source image or historical clean factor pass supplies those current missing implementations.

### One coherent scope and consumer disposition

Prospective F362 source scope is existing Native document.rs/template.rs/field.rs and lower document.rs/text.rs. Existing placeholder.rs supplies the one unchanged substantive mapped discovery core and may receive genuine tests in its current module. The source roster at actual claim must include integrated F393/F405. No new crate, module, source file, trait, feature or type generic is selected. Tests use the existing unit modules and integration entrypoints.

| Current substantive consumer | Selected change and retained behavior |
|---|---|
| Native document.rs copy_template_source_range/retain_template_source_range and prepare_template_source_programs_in | Replace duplicated inventory representation with actual qualified parent Arc/range or genuine Unscoped owned bytes. Carry actual parent Arc into every root/recursive constructor. Do not remove a required selected Source producer |
| Native template.rs TemplateProgram/TemplateProgramItem constructors and clone consumers | Replace actual inventory raw/source duplication with the concrete TemplateInventoryBytes. Clone only the actual Arc/range for Scoped and the actual Vec for Unscoped. Do not keep an empty Vec pretending to be data |
| parse_program, validate_program_numbering, flattened_execution_items, fragment_root_start_tag_end and exclusions | Borrow bytes synchronously from that actual carrier, retain original owner/ContentLocation and exact relative bounds, and keep parser-required selected Source/namespace closure paid |
| replay_program_blocks, restore_paired_copy_root, replay_program, prepare_chart_edits and render_grammar | Consume borrowed inventory for comparisons/slicing and retain genuine output producers. F393's approved TemplateReplay carrier owns replay bytes independently. No second raw replay buffer or removed selected output publication is introduced |
| template_require_cell_source, template_publish_program_source, template_import_repeated_blocks, template_require_cell_paragraph and template_publish_program | Translate view-relative requests into checked parent-absolute intervals and invoke actual charged producers. Keep empty-cell/final-section framing, importer identity, source roles, callback order and atomic package commit |
| TemplateMainSources::read_document and scoped Field fragment package loader/opening_pair | Where the actual read is required, retain the joint reader's actual returned model, Source and installation identity. Legacy/hinted/reused-model paths receive no fabricated identity. This necessary pair alone does not authorize terminal reuse |
| Current main inventory and template_note_identities | Reuse physical input only under complete actual model/package/operation/current-installation and role/work checks. Retain actual note take/read/put on success and its genuine partial effects on failure. Ordinary unsupported paths execute their original paid producer once |
| prepare_current_field_models and every actual preparation gateway | One genuine from-read preparation on the one moved returned model, consume preservation synchronously and retain continuity only with that visited owner's actual no-slot-install. Never transplant a late effect token or infer preservation from bool/PartialEq |
| prepare_unowned_textbox_edits and template_raw_sources_scoped | Only the actual qualified main-only raw-part set can use the new discovery terminal at its selected late frontier. Some(empty), None and Err have the exact separate dispositions below. Related/multi-part raw production retains the old path and original ordering |
| Public Native/Python render, save/reopen, held-state and hash consumers | No new public Native/binding method. Intentional no-output Result/framing changes are disclosed. All real final publishers, callbacks, older errors, opaque XML and atomic commit boundaries remain |

The current-Base source census must enumerate every changed Program/Item/raw/source access and actual typed initializer, including existing tests and cfg branches. Historical40-location/69-diagnostic discovery is comparison evidence only. The finite consumer names above and source-backed constructors are the approved implementation work list, not permission to omit a new caller. A newly incompatible actual caller is a normal registered finding, not an implicit API expansion.

### Exact inventory carrier and coordinate contract

```rust
enum TemplateInventoryBytes {
    Scoped {
        parent: std::sync::Arc<rdocx_oxml::document::ScopedWordSource>,
        range: std::ops::Range<usize>,
    },
    Unscoped(Vec<u8>),
}
impl TemplateInventoryBytes {
    fn bytes(&self) -> Result<&[u8]>;
    fn scoped_piece(
        &self, relative: std::ops::Range<usize>,
    ) -> Result<Option<(
        &rdocx_oxml::document::ScopedWordSource,
        std::ops::Range<usize>,
    )>>;
    fn select(
        &self,
        operation: &mut rdocx_oxml::document::ScopedWordOperation<'_>,
        relative: std::ops::Range<usize>,
    ) -> Result<Option<rdocx_oxml::document::ScopedWordSource>>;
}
```

The existing private template_inventory_range constructor retains its selected StorySource/range/scoped-operation-plus-actual-parent-Arc operands. The enclosing program builder must receive the actual Arc, not fabricate one from an equal Source or raw bytes. Require exact source-storage identity, requested interval bounds and actual operation/sticky validation using the already selected genuine empty composition. Empty validation does not grant input or copy entitlement. All actual parent offsets remain physical byte positions, including BOM, raw nested owners and final SectPr. For relative selection r, require r.start<=r.end<=stored_range.len and checked parent start additions within the actual parent. Invalid/reversed/overflowed/foreign selection keeps its real ordinary error. Empty valid selection is allowed. A carrier's retained full parent gives no authority to unrelated parent intervals.

bytes only borrows the already held range. scoped_piece returns genuine Source plus parent-absolute range without allocating or admitting it. select invokes the actual old composition/selection on that range once and retains its charges and error. Unscoped owns real copied bytes and returns None for scoped selection, preserving its genuine existing unscoped producer. A view, Arc clone, equality, name, map length or successful parser never mints Original/current/Field authority. Current_main_model_matches_package reuses the complete existing flush comparison and preflight, not an abbreviated body equality or opening-token cache. A same-valued replacement package Arc or different operation still cannot qualify the old paired Source.

### Complete public API and ownership contract

The exact selected F362 additive public surface is FOUR operation methods and TWO opaque types, exported only by the existing rdocx_oxml::document module. Existing ordinary APIs keep their signatures. F405's own Body field and APIs are counted in that separate provider, not as new F362 methods. No crate-root re-export, Python/WASM/CLI API, stable layout/ABI, Default/Eq/getter/attachable constructor or caller-minted token is introduced.

```rust
#[doc(hidden)]
#[derive(Clone)]
pub struct ScopedDocumentReadIdentity { /* private operation Weak and installation Arc */ }

#[doc(hidden)]
pub struct ScopedFieldReadPreservation { /* private, synchronous, no Clone */ }

impl ScopedWordOperation<'_> {
    pub fn source_document_with_read_identity(
        &mut self, source: &ScopedWordSource,
    ) -> Result<(CT_Document, ScopedDocumentReadIdentity)>;
    pub fn document_read_identity_is_current(
        &self, source: &ScopedWordSource,
        identity: &ScopedDocumentReadIdentity,
    ) -> Result<bool>;
    pub fn prepare_template_field_from_read_with_preservation(
        &mut self, current: &crate::text::Field,
        source: &ScopedWordSource, read: &ScopedDocumentReadIdentity,
        normalize: bool,
    ) -> Result<(crate::text::Field, Option<ScopedFieldReadPreservation>)>;
    pub fn discover_original_template_textboxes_from_read(
        &mut self, document: &CT_Document,
        source: &ScopedWordSource, read: &ScopedDocumentReadIdentity,
        excluded: &[std::ops::Range<usize>],
    ) -> Result<Option<Vec<String>>>;
}
```

The joint reader shares the substantive ordinary reader, runs all old Source/map/admission/parser/returned-fact stages in order and mints its identity only with that actual successful document installation. Legacy readers allocate no unused identity. Preserve the actual local-read-first then Source-facts lock acquisition, guard lifetime, assignment and poison/drop priority from the resolved D1 contract. Successful document replacement gets a fresh identity and successful paragraph/notes/comments replacement retires it. Failed reads preserve only facts/installations that actually survive that old algorithm, not imaginary rollback of registry, work or parser effects. The checker preserves Source membership before identity checks and operation mismatch before acquiring its facts lock. True means installation currency only at that observation.

The preparer runs its old preflight, read/source/origin registration, real lease, clone and normalization once BEFORE deciding Some. Some means that real normalization did not write/replace the selected current Field state. It is not equality to the historical read or a certificate that there were no earlier public edits. normalize=false, unsupported/currently changed storage, stale installation or actual rewrite supplies no preservation effect, with the actual old successful Field or old error still retained. Consume Some at the actual Native owner alongside its original no-slot-install decision, then drop it before leaving that visit. No list, retained token, getter or later lookup exists.

### Native one-read custody and error placement

Preserve initial model resource preflight, operation construction, complete first template_programs_scoped and actual callback-location work in their original order. Only after their success perform one actual joint document read from that retained first-flush Source. A reached new lower-root error now precedes later unvisited preparation/bundle/raw-producer errors, as selected Q437. Do not pretend universal old-Native-error priority. Within each reached old lower producer preserve its actual guard/parser/map/fact/registration/error order and partial effects. No callback is moved or repeated to acquire this pair.

Move the actual returned CT_Document ONCE into the candidate DocumentModel and retain the exact model/Source/identity/current package/frame association. Do not keep a second strong or Weak model merely to preserve a pointer. Unknown DerefMut, real COW/dissociation, field push/install, owner replacement, actual model/main-part/Source/root/Body/frame replacement or current-installation loss retires continuity. Explicit private preparation gateways can preserve only their actual selected no-main-write branch. Numbering restoration preserves only its original real no-assignment predicate. Actual nonempty sorting/remapping/writing invalidates. Keep all old debug aliases/oracles and COW behavior, even when they force a decline. A lost association never revives from equal bytes, package name, changed=false or terminal success.

The second WHOLE inventory still executes at its original position. Check actual owned model custody, same package/main Source and root/Body/frame association after that complete call and again at the late raw-selection frontier. Call the actual identity checker on that Source/identity, preserving errors and false declines. No previous checker result spans a later mutation. Field/source-container class and Native history are independent proofs. The finite direct class is one actual Body child Paragraph, one eligible run and one actual Parsed Simple scalar Field, constructor-born flat storage and the canonical unchanged selection, with unrestricted genuine pPr and sectPr. Unsupported nested/typed/ordered/raw/control/hyperlink/alternate/cache/pending state declines before paid terminal preparation. No PAGE-name-only rule or generalized scalar proof is selected.

### Q-S961-INT-1673, use the operative approved F405 Body contract

The earlier Body-context signature references in this plan and historical bounded packets are superseded only at the provider seam by the operative F405 prepared-plan/context blocks and its precedence section1437-1448. In particular do NOT reinstate either the old root_start(Some(&ParagraphStartContext)) proposal or F405's superseded four-operand version. F405's selected current private signatures are:

```rust
impl RootAttributePlan {
    pub(crate) fn read_body_record(
        raw: &[u8],
    ) -> Result<(Self, Vec<(String, String)>)>;
}
impl CT_Body {
    pub(crate) fn root_start<'em>(
        &self, plan: Option<&RootAttributePlan>, role: XmlWriteRole,
        parent: Option<&EmittedBindingSnapshot>,
        emission: Option<&'em FieldXmlEmission>,
        capture: Option<&ParseCaptureWork<'_>>,
    ) -> Result<FieldXmlStart<'em, 'static>>;
}
```

The F405 substantive Body implementation and context construction live in text.rs. ParagraphStartContext fields remain text-private. Its operative fields include actual destination, resolved omission guarantees, inherited late-w14, original input scope and actual capture. Its existing contextual Record/Plan mergers return `Result<Option<Vec<(String,String)>>>`, the actual decoded original declaration layer, before Publication rewriting. F362 consumes that real handback and does not reparse the record, discard a required original overlay or reinterpret emitted declarations as input. Context-None/Source ordinary adapters retain F405's exact None behavior and original work. F362 does not add another public context, merger or provider type.

The terminal first retains the selected second document validation and actual document-root start. Build the root plan with the actual shared planner and root frame omission POLICY, retaining its owned snapshot and binding Vec. Root input scope comes from the actual current root's input metadata as F405's ordinary contextual document writer does, not from emitted declaration spelling or a Source rescan. Then execute the real Body model admission. For current Body.root_attributes Some, call the actual read_body_record ONCE after admission. Retain that owned RootAttributePlan and its returned actual declaration Vec through all following semantic consumers. None performs no record parse. Do not count that old stored record or generated plan as a new physical input or new B_model capacity.

Call actual body.root_start with the retained plan.as_ref(), Publication, Some(&actual_root_snapshot), emission=None and Some(&actual_same_operation_capture). The parent Some is mandatory even when the Body record is None. parent=None is the provider's real standalone/absent-parent contract, not a fallback for unavailable terminal context. The record plan argument None is a different value meaning no current Body record. The terminal never installs prospective TLS and never calls start.write.

If actual current record presence is Some, including a redundant/declaration-only record, plan the Body child scope once from the actual generated opening and actual root snapshot. Retain its original-input overlay built from the current root input plus the SAME already-decoded Body declaration Vec, where later local input declarations win. Retain the Body destination frame separately. If record is None, reuse the actual root context/plan directly with no extra Body plan/flattening, as the selected no-record terminal policy requires. This does not erase F405's actual original child captures or change ordinary Body writer scope handling. No original namespace is synthesized from a generated output declaration, and no main Body attributes migrate to a wrapper or Field.

Resolve each snapshot's canonical r/mc/wp guarantees from its own actual binding Vec and inherited FRAME POLICY. Resolved bits are not the child's policy. Preserve replacing-root foreign-wp withholding, actual child restoration of other permitted bindings and lazy effective foreign-w14 versus inherited late fallback. Prepare the actual paragraph opening with its current record and original-input overlay using F405's contextual merger/result. Keep the returned owned declaration layer and paragraph child frame through the same Field semantic prefix. pPr-local declarations remain in that omitted publication subtree and cannot name the sibling Field's destination. There is no extra scope installation, serializer, Source getter or record scan.

The complete private text entries now have these exact signatures:

```rust
pub(crate) fn qualify_scalar_read_terminal<'current>(
    document: &'current crate::document::CT_Document,
    class: &ScalarFieldReadClass,
) -> Option<(&'current CT_P, &'current Field, &'current [u8])>;

pub(crate) fn prepare_scalar_read_terminal_prefix(
    document: &crate::document::CT_Document,
    document_start: &BytesStart<'_>,
    paragraph: &CT_P,
    field: &Field,
    raw: &[u8],
    work: &WordOperationWork,
    capture: &ParseCaptureWork<'_>,
) -> Result<()>;
```

The seventh actual capture operand supersedes the earlier six-input prefix only. It remains within the strict seven-input limit and adds no fifth F362 public method or new type/generic. The actual operation supplies its already approved F405 body_capture_work handle BEFORE taking the mutable Q496 output/lease loan. This handle owns the SAME Scoped operation identity/account and is independent of the work loan. It is not a fresh for_document/for_field MODEL root and its presence does not reset/increase capacity, spend, refusal or poison. No immutable borrow of self/work spans the later mutable preparation loan. The qualifier remains two-input, bounded direct owner selection and the real canonical unchanged-source decision, with no paid registration or context production on decline.

The new terminal keeps the real Source facts guard through qualification, semantic prefix and mapped discovery. Q496 texts/raws/fields remain caller-owned. Evaluate the prefix using lease.work and the actual capture handle, capture its Result, drop output before lease, restore actual capture and release prefix Field/publication/root guards, then propagate that Result or enter discovery. Never relock Source.read_facts from the helper. On a reached old mandatory Result, propagate that original cause without replacing it by a later sticky Body finish error. On an otherwise-successful public return, including a declined None after its earlier mandatory checks or successful Some, run F405's existing same-owner sticky finish rule after those checks before returning. This neither manufactures a new root nor skips any reached old error. No old failure is retried. The actual account and real prepared plan/declaration/binding/lease lifetime costs remain visible.

### Late lower terminal algorithm and exact Result boundary

1. check_source, actual current document resource admission, one facts mutex and original missing-successful-read error precede class decisions. After those mandatory checks obtain the actual same-operation body_capture_work handle once, before any successful None return. Under that SAME guard compare operation/installation via private nonlocking predicates, require the complete constructor-born no-Start-local-txbxContent EOF fact and actual scalar class. Unknown, family replacement, false/partial observation and unsupported/currently changed Field decline before terminal registration. A private Source/class bit never bypasses those Results.
2. Require qualifier's actual current paragraph/Field/raw operands. Its shared scalar container predicate and canonical unchanged selector run once, with their real recursion/temporary Vec cost. Native has already proved the separate continuous custody. No equality or historical source pointer is a sufficient shortcut by itself.
3. Reuse the SAME Body capture handle obtained after the phase1 mandatory checks and before any supported-class return. Declare the Q496 caller vectors at the selected positions and populate actual returned-block inputs and Field origin registration once, and create the actual old output/lease. Do not renew Source roles, erase map/registry/sticky errors or release input containers to finance later work.
4. Revalidate the current document and retain its actual generated root start at the selected second-validation frontier. Execute the seven-input semantic prefix with Q1673's prepared Body plan and actual input/destination contexts. Retain real paragraph/Field admission, first normalization budget, unchanged raw selection, selected/supplied/retained map precedence, second retained-root admission/budget and map-length error BEFORE roots-empty. The prefix does not execute property publication or reserve/materialize retained-root output. Semantic plan errors still propagate.
5. Drop output before lease, release Field guards and restore existing capture, leaving Source facts held. Build the actual combined map/WordFieldInput and call existing replace_original_template_literals_in once with the actual Source, actual normalized exclusions and literal empty replacements. Preserve exclusions -> registry failure -> sticky -> empty operand setup -> cursor -> actual full mapped walker -> final xml.to_vec/input-map clone and real drop order. No new no-output walker or copied policy is introduced.
6. After genuine discovery success, return its ACTUAL logical text Vec in Some, qualified to be empty for the accepted full absence class. Do not fabricate an empty Vec, erase contrary actual texts or introduce a new runtime error policy to hide an incorrect class. No outward Source or new read installation is created. Apply the actual same-owner Body sticky finish rule after old mandatory Results. A failure propagates with no paid fallback. An unsupported None before registration takes the one old route, also after its reached mandatory checks and applicable same-owner finish.

Some(empty) means only logical empty main discovery. None means unsupported/stale before terminal work and invokes the unchanged paid model/discovery route once. Err means an actually reached mandatory failure, with no fallback. There is no new Source/output wrapper, refunded reserve, allowance reset, role restoration, late preservation token or cached output. Initial actual raw part names must contain only current main. Related/multi-part domains retain their old route to avoid moving main discovery errors before related constructors. The actual public pipeline still runs its later phases and can return count0 without changed publication. The terminal is not a certificate of whole-writer acceptance or whole-render success.

Q442 intentionally omits the unrequested main model emission and pPr publication subtree. Its output-dependent errors/reserves, property-only rejection, generated pPr/rPr reparse, border/tab merge and output namespaces do not occur here. Do not promise they run eventually on !changed. The exact same helper reached by REQUIRED current Field/root/map/Body semantic work retains its actual error and account. Actual later requested publication retains its original Result and commit-after-success. Q1673 forwards the real Body account through required semantic planning and discovery, without reintroducing omitted property publication merely to reproduce a spend counter.

### Work, funding and invalidation contract

Inventory view retention allocates only real Arc/range metadata and its actual carrier storage, never another XML buffer. A1's zero-extra-inventory-copy claim excludes the existing genuine selected parser/output producers, the terminal's real mapped walker copies, captured model metadata and F393's independently owned replay output. No benchmark or zero-allocation claim follows from eliminating one representation copy.

The joint-read installation Arc and operation Weak have actual allocation/control-block lifetimes and eventual drops. Scalar class storage, source Weak, Native continuity, model handle, actual code paths and new F405 capture Arc borrow/clone all have their actual measured costs. Q496 texts/raws/fields, prepared plan and decoded declaration Vecs, raw-map clones, root/Body/paragraph frame Rc chains, binding Vecs, start buffers and final discovered output/map overlap their actual lexical lifetimes. The mapped walker still owns its actual reader/writer/cursor/output transport before xml.to_vec and map clone. None of that is free or invented source credit. Include failed prefixes, capacities and drop work in actual resource observations.

F405 separate Body capture obeys its actual held-forest source-domain accounting and checked K*B_model limit. Current/generated/prepared output and stored plan buffers grant0 new input. Preserve actual initial XML/Scoped versus MODEL accounts and no later Body capacity gain from Source registration. Preserve all old NormalizedOutputWork, Field work, selected-template-copy budgets, poison behavior and actual independent refusal priority. A Body finish guard cannot replace a reached earlier old error. F362 adds no allowance, blanket memo entitlement, debit subtraction or speculative reserve/refund. F353 exact-per-Field credit is not needed for base LOCAL and is never supplied by an inventory view.

Real Current/Original/frozen dedup semantics remain distinct. First unchanged-original inventory does not activate frozen Field work. One actual from-read preparation is not combined with a prior frozen activation. Source copies spend their real selected physical-original union, and current model work uses its actual semantic owner. Preserve all actual copied publication coverage and later selected-copy debits. The complete actual role/image/copy work proof must compare those real terms on the final source, not infer funding from equal output, a checker, a scalar class or a passing parser. Cold first ingress and required physical202 remain mandatory independent of a prepared warmup cohort.

Every main model/package/Source/root/Body metadata mutation or read-family replacement retires the applicable Native/read association. Actual current metadata replacement/deletion must still reach its real owner on the paid path, with its actual errors/accounting. Some record presence, including redundant content, is distinct from None and distinct from a supplied parent=None. No metadata deletion or properties=None eligibility narrowing evades those checks.

### Whole acceptance and genuine LOCAL matrix

The following18 current-source discriminator groups consolidate the existing acceptance obligations. They supplement, never relabel or replace, historical18-criterion artifacts. A1-A12 and B1-B4 remain their original definitions, including every earlier failure and unresolved runtime gate. These are prospective observable case groups, not18 new stories or executed tests.

| Group | Existing acceptance | Genuine input and exact local/final observation |
|---|---|---|
| D01 | A1/A8 | Actual zero/one/20 inventory passes on the same parent retain actual Source Arc/range, with no additional XML buffer or Source factory and no paid-copy renewal. Required real parser/output copies retain their counters |
| D02 | A2/A3 | Body/header/footer/notes/nested table/control/alternate/textbox inventory keeps exact bytes/AST/physical owner/ContentLocation and checked root-relative/parent-absolute offsets, with F363 BOM positives replacing the old inherited BOM-refusal diagnostic |
| D03 | A3/A9 | Gap/prefix/suffix/empty-cell/section and imported fragment selection pays the actual required producer once, preserving selected maps, source roles and original namespace/schema order |
| D04 | A4/A6 | Equal bytes in distinct buffer/package or foreign operation, reversed/out-of-view/overflow range and unknown/generated correspondence never qualify the old physical Source. Actual errors/declines and held state are checked |
| D05 | A5/A6 | Genuine public add_tab/add_break/cache/instruction/dirty/lock/typed/nested/direct model/package/root changes retire currency without touching held originals. Save/reopen and current metadata replacement/deletion remain actual controls |
| D06 | A7/A9 | Original/current/generated/mixed/partial sources retain separate ledgers, real Field owners, sticky errors and finite paid allowance. No view or Source equal-bytes clone supplies new input or another key's credit |
| D07 | A8/B2 | Actual growing physical owners1/8/16/32 and repeated model versions retain bounded representation copies/capacities and unchanged raw/qualified fallback outputs. Paragraph-item growth is measured separately from physical-part growth |
| D08 | A10 | Genuine Unscoped Vec data stays owned and its old parser/producer route stays exact. Scoped constructors cannot silently fall back to literal copied bytes after an unsupported proof |
| D09 | A11/B1 | Old canonical duplicate-materialization or hard202 producer provides genuine semantic RED after setup/admission. New private type absence or compile failure does not count. Final current-Base LOCAL has no unapproved F353 dependency |
| D10 | A1/A9/A11 | Exact unprepared first public physical202 PAGE/cache7 through legacy/version1 and its real relevant formatter route reaches desired Ok0, same actual reader Source Arc and factory0 across0/1/20 inventory schedules. No hidden read/prepare/warmup or disabled assertion |
| D11 | A4/A7/A11 | Joint read installs identity only with the actual returned model, legacy/family successful replacement retires it, actual failed-read survivor state/lock/poison order remains, and mutated returned model does not gain authority merely from current identity |
| D12 | A5/A9/A11 | One moved model and actual one-owner preparation/no-install joins preserve real continuity through complete second inventory. Slot install, actual write, replacement, COW/alias and every actual gateway retire it, while the real no-assignment numbering branch may preserve it |
| D13 | A2/A7/A11 | Full EOF fact sees foreign/opaque/local txbxContent Start at any depth, distinguishes Empty, failed/incomplete admission and byte insertion, and never comes from a second scan or qualified-owner absence alone |
| D14 | A9/A11/B1 | Actual initial resource/operation/first-inventory/callback errors precede new read. New read Err precedes later unvisited operations only at selected Q437 boundary. Old reached errors/partial effects retain their actual cause, with no catch/retry |
| D15 | A5/A7/A9/A11 | Genuine current F405 Body Start/Empty and None/redundant/namespace-only/malformed/currently replaced records use prepared plan/declaration result, actual original/destination contexts, inherited policy/late-w14 and SAME Body account. Old mandatory errors win before sticky finalization |
| D16 | A9/A11 | Some(empty) proves actual main-only logical discovery while retaining real mapped walker/copies and no outward Source. None performs one paid fallback, reached Err no fallback, and all actual Field/root/map/exclusion/registry/sticky failures remain |
| D17 | A9/A11/B3 | Nondefault/positioned pPr remains in eligible scalar domain. A genuine property-only old producer error is omitted by discovery-only contract, !changed may avoid publication, and a later real requested writer retains its old error. Required Body/Field/root errors cannot be called property-only |
| D18 | A12/B4 | Independent whole-design review approves this exact LOCAL contract, actual implementation microscope0/0/0 and scoped gates precede provider integration. Unchanged49 harness, Native/installed Python, Word/schema/oracle, SemVer/F321 and all final sprint union riders remain explicit |

The genuine LOCAL gate is the four named inventory/currentness/resource tests in the existing Test plan plus the affected existing template/source regression bank, the exact current hard202/first-ingress terminal/custody groups above and the F405 contextual Body/account controls that this consumer reaches. Actual selectors and current cfg source roster must be sealed with the claim's test-first preparation. Keep existing78 historical affected regressions in the denominator and add any genuine affected current cases, without treating old78 as an executed current result. Same-input installed Python uses the existing native public consumer and cannot be replaced by directly calling a private lower terminal. No new test file is selected.

Mutants cover equal-value instead of physical membership, omitted operation/sticky check, lost parent offset/out-of-range acceptance, extra inventory copy, skipped complete current-model comparison, byte equality for package Arc, identity-current as sole certificate, missing Native no-install join, retained late preservation token, omitted family invalidation, lost Body record/input overlay or capture, wrong Some/None parent semantics, omitted root/Field/map guard, missing physical EOF depth, skipped mapped walker/copy, hidden fallback after Err, omitted property-domain positive and use of a different funding owner. Require actual compiling/admitted semantic/work failures and byte-exact restoration. Survivors, setup/compiler failures and earlier-prefix failures remain honestly unqualified. No quota assignment, fake Source/class/token, learned expected output, new input, hidden warmup, baseline re-recording or broader allocator experiment supplies a kill.

### HLD, risk and lifecycle closure

Implement HLD03 architecture ownership/continuity and explicit discovery-only versus publication roles, HLD04 physical Source/current/Original/frozen/body-capture distinction and real copy funding, HLD10 four public methods/two types plus Q437/Q442 Native Result/None/Err boundary and F405 operative private interface, and HLD14 exact F362 dependencies/acceptance/provider distinction. This is the unchanged authoritative four-file HLD work list. Describe current implemented intent, not this historical investigation trail. No second backlog or design plan is created.

Risk routing includes parser/serializer namespace/schema/opaque preservation, cached read facts and current-model/installation invalidation, bounded allocation/work optimization, public lower Rust additions and auto-traits, intentional public Native error/framing behavior, shared template/grammar/Source behavior and actual F405 shared account use. Qualified external/native output, installed Python/WASM/SDK and package compatibility, full Source/resource/role and quiet RSS/timing belong to the final integrated union. SemVer sees doc-hidden types/methods and F405's separate exhaustive Body field break. No patch-compatibility, zero allocator overhead, stable16-byte ABI or benchmark result is promised.

Original49 baseline entries remain immutable. Any intentional current serializer framing/output delta must be its own labelled behavior commit with reviewed expected bytes/delta and Tests/Harness trailers. Historical six D3/note semantic agreements do not authorize a new byte baseline. Preserve every old failure and exact source epoch. Current canonical discriminators, complete current function/initializer/cfg consumer inventory, borrow/type/lock/drop proof and actual role/funding/capacity evidence are implementation qualification. An actual contrary source constraint is a new finding to fix under the standing ruling, never an undocumented contract weakening.

A different independent whole-contract pass must assess this consolidated draft, including Q1673, against operative approved F393/F405 and complete original acceptance. Clean design review can support approval without inventing current provider completion. Claim waits for actual integrated F331/F363/F393/F405 LOCAL and source ancestry. Scoped verification, repeated microscope to0/0/0, HLD impact, prepare/integrate, policy checks after actual status changes and all final union gates follow the ordinary lifecycle. Nothing in this draft changes delivery rows, grants source/runtime authority, approves itself or marks F362 done.


### Q1673 paragraph declaration handback and exact ordinary adapters

The selected old F362 paragraph-start return cannot silently discard F405's new actual original-input declaration layer. Keep it separate from declarations parsed from the generated destination start. The governing private CT_P factor is now:

```rust
impl CT_P {
    fn prepare_xml_start_at<'em>(
        &self, para_id: Option<&str>, role: XmlWriteRole,
        source_context: Option<&[(&str, &str)]>,
        context: &ParagraphStartContext<'_>,
        emission: Option<&'em FieldXmlEmission>,
    ) -> Result<(
        FieldXmlStart<'em, 'static>,
        Option<(String, Vec<(String, String)>)>,
        Option<Vec<(String, String)>>,
    )>;
}
```

The second element keeps its original None-empty versus Some(closing-prefix, actual emitted local declarations) meaning. The third is the SAME actual optional decoded original declaration Vec returned by the provider's reached contextual record/plan interpretation, collected/overlaid in that owner's existing order when multiple actual paragraph records are reached. It is not reparsed from the generated start, cloned from a second record, fabricated when no record was interpreted or treated as Source authority. Source/context-None branches retain the provider's actual None return and add no overlay allocation. Contextual Publication preserves Some(empty) where the actual provider returns it. The existing selected transparent paragraph-result alias, if used for the strict complexity lint, expands to precisely this tuple. No wrapper, struct, public carrier or generic parameter is added.

Ordinary paragraph writing retains the original start/root-record/paraId/qualification/empty predicate, child destination-scope planning and IO positions. It consumes the third element at F405's real original-child-context construction, overlaying those original input declarations on the supplied input layer, while using the second element for actual emitted destination declarations. Its actual local owners survive through the same generic content/Field/error interval and drop in reverse order. The terminal uses exactly that same substantive preparation and input/destination separation, with no properties/content/event write. The finite scalar class normally has no extra root-record payload, but the general shared factor must still preserve real root records in its ordinary caller rather than depend on the terminal's narrower class.

The earlier `_at` Record/Plan proposals do not select a second parser or parallel merger beside approved F405. Both actual decoded-plan and encoded-record adapters use the SAME provider's six-input substantive merger with the extended private context and `Result<Option<Vec<(String,String)>>>` handback. Ordinary adapters retain their actual Source/Publication/context-None semantics and lazy query points. Current names may be retained directly when those owners are factored. A renamed private `_at` owner must contain that SAME substantive body and its real declaration return, never wrap an unchanged ambient/Oxml-only counterpart and infer the missing context afterward.

The seventh prefix capture is acquired through the actual operation's body_capture_work ONCE after mandatory Source/model/read-facts errors, before a class mismatch can return successful None, and before the mutable output/lease borrow. The owned same-operation handle does not borrow self or facts. Every successful None or Some applies the existing sticky Body finish after all mandatory Results actually reached by that branch. A reached Err wins unchanged and does not get replaced by finalization. Facts remain held through the actual synchronous discovery interval and finish, with no call in this path reacquiring that facts mutex. Capture finalization uses its own actual Body owner synchronization and no Source-facts lock. Exact actual lock/capture/drop/source qualification remains mandatory at implementation freeze.


### Actual initial operation and account construction

The Native operation constructor is the one already selected by approved F405, using its actual TemplateBodyInput and with_template_word_inputs_with_body_work contract at the existing operation-creation frontier. It carries the genuine already-owned current forest account, not a second for_document root created by this optimization. F362 reuses that actual owner through body_capture_work and never chooses account presence from a map, Source pointer, model equality or successful identity check. Old external operation constructors retain their own actual F405 constructor/domain policy. Asking a new terminal through such a genuinely constructed operation cannot supply a forged MODEL entitlement, missing source context or larger capacity. Its actual provider checks and errors still govern. This adds no F362 public constructor or cross-crate account accessor beyond the approved provider interface.

### Q1673 reconciliation with integrated F-X405 at 39c634d16

In the integrated provider, a paragraph can carry its complete original namespace frame. The ordinary writer needs that frame from opening qualification through content emission. For this provider the populated middle element of the private paragraph opening tuple contains the closing prefix, the emitted local declarations and an `Option<EmittedBindingSnapshot>` holding that complete frame. An empty element still has no middle element. The third element remains the provider's actual optional decoded original declaration vector. The explicit opening context supplies the original and emitted contexts independently.

The ordinary writer installs the captured frame for the same content-writing interval as the integrated provider. The discovery terminal uses the captured frame directly with its explicit destination. Neither caller reparses the paragraph to reconstruct the frame. Verify absent, present-empty and populated original layers, a distinct emitted destination, Source and context-free Publication, plus the existing ordinary and scalar-terminal controls. This private representation changes no public method, source authority, result, work account or acceptance criterion.
