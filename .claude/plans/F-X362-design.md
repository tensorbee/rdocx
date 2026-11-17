# F-X362, Borrow qualified template inventory Source ranges

**Status**: draft
**Sprint**: S96.1
**Size**: M
**Depends on**: F-X331, F-X363, F-X393
**Test gate**: regression

This canonical plan remains draft. The current read-context amendment below governs new public API proposals and supersedes historical Native-only/no-lower-API claims. All earlier composed evidence remains historical at its named source, not current shipping qualification.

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
