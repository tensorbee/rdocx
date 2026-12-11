# F-X385, Preserve source correlation for drawing runs at complex field boundaries

**Status**: completed
**Sprint**: S96.1
**Size**: M
**Depends on**: none
**Test gate**: regression

## Problem

The first `SourceSnapshots::body` at `crates/rdocx/src/comparison.rs:9468` reads the source-faithful model. The guard then clones and normalizes drawing IDs and relationship graph values at :9475. Its private `project_source_body` call at :9536 passes this analysis model with the ORIGINAL source. A second mandatory checked snapshot at :9896 can consequently test altered outside-run drawing values against a complex Field's original shared-run shape. Related-story normalization at :9732 to :9758 similarly normalizes its model before source correlation.

Lower `text.rs:22995` to :23048 retains the original span only when outside-run shapes and boundaries still correspond. Comparison's split-field fallback near :25127 can then refuse. This is source-supported cause analysis, not an executed current RED. Q-S961-INT-137/C13 registers the complete drawing/Field scope. It does not approve skipped reads, relaxed Field equality or normalized data as source authority.

## Spec reference

- `docs/hld/03-architecture.md`, opening physical Source/owner, call-local value and transaction-lifetime rules.
- `docs/hld/04-opc-and-packaging.md`, comparison source-span patching and `Checked Word operation source ownership` at :2494. Equality and graph normalization grant no Source or writer authority.
- `docs/hld/10-bindings-spec.md`, comparison/default/ignore contracts, all-story revision inspection near :3118 and resolution near :3256.
- `docs/hld/12-testing-strategy.md`, `Test taxonomy` at :320, constructed fixtures and source-bound Native/installed/final qualification.
- `docs/hld/14-development-backlog.md`, `F-X385` at :10398 and Q137/C13, retaining all missing controls and shared final riders.
- `.claude/skills/differential-testing.md`, `Composition and discriminating fixtures` and `Compatibility facts and oracle provenance`.

## Source and intake provenance

Draft Base is canonical `sprint/s96.1` HEAD `4da5d6d7`, with the actual pre-existing modified F353 plan and four shared registration records, untracked F386 plan and two review reports. This draft changes none of them. CURRENT_SPRINT:125 and BACKLOG:985 record F385 pending. No F385 plan or progress file existed before this author phase.

Authenticated intake2 is `.claude/scratch/S96.1-github-intake-20261117-1`, manifest `9e142b969797ff458049a31eeaff94e44fdf5ec3145b074e3a440df0a8126f17`. Read HANDOVER/MATRIX C13, NEW-GAPS, PR450 body Findings1 and exact verified-head regression at :413118. PR450 head `d3c5dc4e793273af0879cb3b19e3884e925df657` deliberately keeps the refusal. Its report of90 accepted cases when skipping the second read is donor evidence only. That probe is forbidden as a repair. No donor source or script was executed and no donor runtime, native or timing result is adopted.

| Current primary file | SHA256 |
| --- | --- |
| `crates/rdocx/src/comparison.rs` | `23533230d8bacd4a03cc52dde9ab26fb586d52d0f76c31649a09c09b428b8aa3` |
| `crates/rdocx/src/document.rs` | `6ba15d6715602be611a9f7a136e87ebad180565d316c7f2e87817903f208aa87` |
| `crates/rdocx-oxml/src/text.rs` | `77b779b18603be968129a57f3a2323505a147ac854ee03e5beeb1c2b28c5a20f` |

The concrete normalization cause is established for typed DrawingML inline/anchor objects. The same cause is NOT established for VML or every field/related context. Those remain required controls and factual work, not silently excluded or declared repaired. F291 is done, F294 and F286 remain in progress. Their original refusal, throughput, memory and final qualification are unchanged.

## Approach

### Private operands and exact callsites

Change only the private operand contract in existing `comparison.rs`:

```rust
fn project_source_body(
    source_model: &CT_Document,
    analysis_model: &CT_Document,
    source: &str,
    bindings: &[(String, String)],
    options: &ComparisonOptions,
    projection: SourceBodyProjection,
) -> Result<Vec<(String, GuardPropertyMarkers)>>;
```

`source_model` is the still-live model actually correlated with the passed physical source/bindings. `analysis_model` is its same-call analysis clone, changed only by the exact normalizers/projection below. They are not interchangeable. No public API, generic parameter, trait, crate, module, source file, flag, predicate cache or lower Field/read accessor is added. No new public representation makes arbitrary pairs valid.

At implementation Base7ce94f4b, F390 integration leaves exactly THREE production calls and FOUR existing unit-test calls. Update all seven. This is the actual current caller census for the approved operand mechanism, not a new consumer domain:

1. Guard postcondition at :9536 passes original `model` as source operand and existing `cleaned`/inspection clone as analysis operand. The first guard snapshot remains at :9468, normalization at :9475, GuardProjection metadata/host walks and existing first-error order remain before the second snapshot.
2. Related owner-local Alignment call at :9736 keeps the source-faithful `story_document` result, makes one analysis clone, normalizes that clone with the SAME `document` and `physical_owner`, then passes both operands and the SAME owner inner source/bindings.
3. Root related-part Alignment call at :9752 follows the same rule on the SAME root inner source/bindings.
4. F298 marked-property unit test at current Base :37082 passes `&model` as both operands because it has no graph normalization.
5. `empty_property_source_projection_checks_opaque_identity` at current Base :37110 similarly passes the SAME model twice, preserving its complete expected opaque/paired/Empty controls.
6. F390 namespace matrix Postcondition call at current Base :36366 passes the same faithful `model` twice, preserving original snapshots and analysis-key confinement.
7. Its Alignment call at current Base :36376 likewise passes that same model twice, preserving Alignment signatures and all existing literal negative controls.

Do not move source parsing, relationship resolution or normalization earlier. Related-story graph normalization still occurs before project_source_body's checked read, as currently. Retaining a source-faithful model does not authorize reusing a previous snapshot or omitting a Field construction. No source bytes are rewritten to match normalized IDs.

### Two checked reads and property mapping

Inside `project_source_body`, retain the existing `story_content_spans`, `SourceSnapshots { properties_only: true }` and SECOND `snapshots.body` invocation at the original position. Pass `source_model`, not `analysis_model`, into that actual read. Collect source properties with `visit_body_paragraphs(&source_model.body.content, false, ...)` and lookup snapshots by those actual source paragraph pointers. Preserve every read, allocation, Field construction, fallible property parse and error before cleaning.

Clone `analysis_model` into the existing local `cleaned`. Apply the existing lazy marked-empty-property removal to its corresponding paragraphs. Every source property ordinal must refer to the SAME physical traversal owner as the analysis paragraph at that ordinal. Equal counts alone are NOT correspondence. This is a private by-construction precondition restricted to the three production transformation chains, not a general source/model zip facility.

The correspondence proof consists of the actual transformation inventory and negative controls:

- `normalize_drawing_identity` at :9961 changes only typed inline/anchor docPr IDs, embed IDs and optional chart relationship IDs. `normalize_drawing_relationships` at :9983 uses actual owner graph lookup and `visit_all_drawings_mut`. It does not insert, remove or reorder body nodes, table rows/cells, controls, paragraphs or runs.
- Native `visit_all_drawings_mut` at `document.rs:27326` first reads each root slot and detaches ONLY a drawing-bearing root slot. A table root containing a drawing may copy its contained payload. Do not promise a per-paragraph clone bound from this root-slot rule.
- `GuardProjection::body/table/row/cell/control/paragraph/run` at :9019 and :8981/:9248 applies recorded changes to matching existing indices. Relationship strings may change. Its host writes clear selected raw host payloads or drawing shape text/text_body/source_text_box_owner, not the containing body/table/control paragraph traversal. Source-qualified host-body writes apply to the existing cleaned analysis model when formatting is preserved, with only host-bearing slots detached. Observing link normalization and errors remain before that application. Its default apply walk skips links entirely, while the existing formatting-ignored inspection behavior stays unchanged. Independent recursive host bodies, outer drawing/envelope and both source reads remain deciding.
- The property walk's exact domain is Native `visit_body_paragraphs(..., false)` at :25873 and its lazy twin :26354. They traverse paragraph controls, tables/rows/cells and nested controls in the same order. They do NOT enter DrawingML shape text bodies or Field-result paragraphs through that ordinary body walk. Those host/result readers keep their own checked source/metadata domain.
- All seven callers must use either the actual same model or the documented same-call clone chain. Passing an independently parsed, stale, foreign, reordered or merely same-count analysis model is prohibited. Do not expose an arbitrary pairing entry point or add a generic equality fallback to bless it.

Tests must observe actual qualified owner paths through mixed body/table/control content and sparse marked property records, including two same-count but different-owner arrangements. They must show no marker applied to a neighbor after drawing detachment or ignore-formatting host projection. A count/bounds check may detect truncation but never supplies the proof above. If an actual accepted transform changes the property walk's physical domain, this design must be revised before implementation, rather than using a new unchecked index map.

### Downstream correspondence boundary

The second faithful snapshot is necessary, not by itself a claim that the complete public comparison succeeds. Audit the downstream consumers before treating the operand change as sufficient:

| Downstream operation | Actual current model/data authority | Preserved boundary and deciding control |
| --- | --- | --- |
| Alignment signature, :9929 to :9933 -> :23240 | Derived analysis `cleaned`, output strings only | `normalized_body_with_options` traverses signatures. Default `run_signature` :22865 delegates Field to the constant `field-owner` at :22896, not `field_span_at` or source replacement |
| Nondefault signatures, :23256/:23270/:23311/:23471 | Analysis paragraphs/runs, modeled policy values and boundary tokens | Attributed run units :17564 and policy boundary :16421 split or count modeled units without source-span correlation. No normalized analysis model becomes a checked Source operand through these helpers |
| Postcondition signature, :23144 | Analysis model plus cloned modeled properties and exact existing Empty-marker policy | It calls the same normalized signature path and property walkers, not a third source snapshot or Field-span helper. Preserve its scalar ordinary-part policy and original snapshot options separately |
| SourceMetadata and shared-root grouping, :9506/:8664/:8703/:8845 | Original guard content and the first actual source snapshots | Original paragraph/run/Field pointers select original source facts. Never redirect these lookups to analysis paragraphs or reconstruct shared-root facts from normalized run equality |
| Related cross-story signatures, :2541/:2552 -> :9698 | Owner-local faithful/analysis pair, then returned signature strings | These values feed signature counts. The analysis model itself is not returned for later source correlation |
| Split-field detachment, :15141 -> :23646, and modeled run spans :25085 | Existing paragraph comparison's original model/source, outside this private signature helper | Keep all actual field_source_run_fragments/replacements calls and errors. Do not substitute analysis clones into comparison producers or use normalized signature equality as source permission |
| Paired textbox shared-root refusal, :24192 to :24253 | Fresh story_document models parsed from each actual qualified textbox inner source and bindings | Each gets its own snapshots and SourceMetadata. Existing shared_root_facts refusal remains. No normalized signature model enters these reads or supplies its correspondence certificate |

This is a static call/data-flow boundary, not executed proof of every accepted field grammar or temporary/borrow behavior. The implementation must keep the THREE normalized models local to their current analysis consumers and preserve the existing original-model routes into paragraph comparison. R1/R3/R5/R6 must exercise both mandatory reads, later detachment/shared-root handling and the actual reopened public destinations. A later correlation failure is an unqualified public result, not evidence that this signature-only argument repair fixed the full case. If an actual failure exposes another normalized-model source consumer or an unsupported owner transform, STOP approval/completion and revise this sole mechanism with its exact source evidence. Do not widen it into an arbitrary model zip, skip that consumer, weaken the lower equality check or declare the downstream refusal resolved by the second snapshot alone.

### Analysis semantics, ownership and resources

Only the analysis operand feeds the existing `normalized_body_with_options` or `postcondition_body`. Preserve Alignment versus Postcondition, ordinary-part scalar Character signature policy, caller original `ComparisonOptions` for snapshots, empty-property-source identities and opaque metadata behavior. Source properties come from source-faithful snapshots, signatures from the derived analysis clone. No analysis docPr0 or graph signature is written into the original model, source XML, package or final revisions.

Keep the source-faithful model, owning source string/bytes, bindings, physical owner and document graph alive through BOTH snapshot reads and property extraction. No source pointer or paragraph address escapes its actual call. Source correspondence is not established by keeping a numeric revision or same owner alive. Do not merge/read across related parts with equal relationship IDs.

The guard already retains original model and analysis clone. Related-story paths need a NEW same-call shallow model clone so source stays faithful while analysis normalization runs. That can force COW detach of drawing-bearing root slots where the old unique model did not copy. This additional real cost is explicit, not zero-cost or an accepted budget increase. Preserve existing lazy graph and cleaning walkers. Source-faithful related parsing plus analysis clone must be measured with the existing callable `begin_model_clone_observation`/`end_model_clone_observation`. Preserve F298's actual `typed[2][0] == 1` cleaning-only-marked-paragraph control. No broad eager paragraph copy or new snapshot cache is authorized.

Existing word-part parse observations may qualify actual callable reader events where they cover this path. They do not automatically count all Field constructors or hidden source reads. Record that limit. Do not invent a Field debug getter, lower cfg(test) export, event counter or new shipping observation API. Mandatory read preservation needs complete Source/callsite proof plus applicable existing observations and actual late-reader failure controls. Any missing measurement stays explicit factual debt. F286/F294 require reconciliation of actual clone/work/timing/RSS effects against their unchanged contracts, never waived by functional tests.

## Consumer map

| Rule | Entry points and outputs | Shared provider and caller policy | Lifecycle stages compared |
| --- | --- | --- | --- |
| First checked Source | guard_source_body/guard_source_body_at at :9420/:9434 | Actual source model and physical owner, guard graphs enabled | First read, actual Field construction/errors |
| Normalized postcondition | Production :9536 -> private :9882 | Source operand original, analysis clone normalized/projected, original options for checked snapshot | Second read, properties, signature |
| Related owner | normalized_story_part :9698, :9736 | Note/comment owner-local model/source/bindings and real physical part graph | Alignment and later public guard |
| Related root | :9752 | Header/footer/root story source and owner-local graph | Alignment and output signature |
| Graph normalization | normalize_drawing_identity/relationships :9961/:9983 | Inline/anchor values only, document+owner resolve actual graphs | Analysis, never source publication |
| Ignore-formatting projection | GuardProjection :8981/:9019/:9248 | Recorded original-index host writes, same paragraph traversal domain | Observe metadata, apply analysis writes |
| Property mapping | project_source_body :9896 and Native body/lazy walkers | Snapshot source paragraph identity -> proved corresponding analysis paragraph | Empty-property removal and marker identity |
| Public Native | Document::compare/compare_with_options at :1128/:1138 | Existing staged default/options and supported story policy | Actual revisions, both resolutions, save/reopen |
| Resolution | revision.rs accept_all/reject_all :507/:512 and existing selective methods | Existing selected-kind/author/owner policy unchanged | Both literal destinations and reopened revision collection |
| Python | existing Document.compare, accept_all, reject_all in binding/stub | Same Native input and flags through actual installed package | Installed comparison, resolution and reopen |
| Existing controls | Unit calls :26020/:26048 and F291/F298 contracts | Same model twice when no transform, exact old assertions | Clone counts, opaque/Empty/pair controls |

Body, header/footer, comment, footnote/endnote and text-box/control/table owners remain the existing accepted public domain, not a new admission promise. Glossary/other unsupported story handling stays current. Text-box inclusion/ignored-story masking and physical related owner selection keep their actual caller rules. No new CLI command, binding or public option is introduced. Existing CLI comparison consumers, where exposed, retain ordinary final qualification.

## Behavior contracts and evidence

| Surface or placement | Exact behavior | Primary identity/location | Deciding evidence |
| --- | --- | --- | --- |
| DrawingML inline/anchor beside complex Begin/End | First and second snapshots use source-faithful model, signatures use graph-normalized analysis | Current comparison/lower span bodies and C13 | R1 current admitted old/fixed RED pending |
| Shared run versus separate runs | Preserve actual physical/shared Field span and typed boundary grammar, no lower equality relaxation | Lower text.rs:22995 to :23048, comparison :25127 fallback | R1/R2 actual XML, parsed admission and both routes |
| VML/opaque/foreign | No source cause asserted from DrawingML. Preserve admitted paths and unsupported refusal, investigate independently | Intake C13 full missing-control scope | R2/R5 actual current facts pending |
| Related graphs | Same textual relationship ID in two parts resolves only through its actual owner/document graph | normalizers and normalized_story_part | R3 opposite graph controls and actual embed/chart targets |
| Ignore flags | All three granularities, ignore_formatting/ignore_fields/text-box/ignored-story policies keep their existing behavior | ComparisonOptions and GuardProjection | R4 branch-sensitive checks, not one common result for every mode |
| Error/atomicity | Preserve genuine wrong-source/graph/field/namespace/resource error order and unchanged caller on refusal | Checked readers and staged public comparison | R5 first Result before observers, no new writer/reader bypass |
| Publication | Actual revision collection and literal Accept/Reject destinations, raw shells/IDs/relationships preserved on reopen | Existing comparison/resolution publishers | R6 with pending output and both reopened destinations |
| Allocation | Both reads remain, Source-faithful related model cost and lazy COW copies measured honestly | Existing clone/word-parse observations | R7 plus F286/F294 final reconciliation |

No numeric conversion, new defaults, new setter/clearing contract or new public payload is introduced. Public Rust methods keep existing `Result<Vec<ComparisonDiagnostic>>`, author/timestamp/error policy. Python compare retains its current keyword-only granularity and ignore flags, diagnostics tuple and actual stale/live semantics. A diagnostics tuple alone is never a revision count. XML validation remains existing qualified reader/placement checks plus final SDK/Word, not a new generic validator.

## Dependency readiness

HLD14 registers **Depends on: none** and this draft preserves it. F291 is done and remains a compatibility contract for source/equality and whole-word behavior. F294 and F286 remain in progress and own throughput/memory/resource qualification, not an excuse to skip checks or claim their evidence. No donor stack dependency or new provider edge is inferred.

Before approval, independently close the source/analysis traversal proof, downstream correspondence boundary, source-faithful related clone policy and actual regression premises. Before implementation, acknowledge the then-current plan/source pins and F291 preservation. If completing this repair requires an unfinished provider API or altered guard domain, route that concrete dependency through INT and revise the sole plan rather than inventing it. Current runtime RED, related/VML cause and resource measurements remain pending factual work, not product questions for the absent user.

## Acceptance criteria

| ID | Input or setup | Expected observation or refusal | Consumers | Local test | Final gate or pending evidence |
| --- | --- | --- | --- | --- | --- |
| A1 | Real valid DrawingML image/chart with changed nonzero docPr and owner relationship value, shared complex Begin run | Actual source-faithful first and SECOND checked reads succeed, normalized analysis signature retained | Body guard | R1 | Current old/fixed runtime pending |
| A2 | Inline/anchor drawing sharing Begin, End, or neither, complete and incomplete/nested field shells | Actual supported physical grammar preserved, unrelated malformed/unsupported cases refuse atomically | Field/span readers | R1/R2 | Source/field/schema final union |
| A3 | Both raw source and normalized analysis differ in IDs but not physical topology | Properties map to actual source-faithful paragraphs and exact corresponding analysis owners | Both private operands | R4 | Independent contract and Source review |
| A4 | Body/table/control/text-box and related owner-local/root graph inputs | Real owner/bindings/part mapping, no cross-part ID substitution or lost raw content | All three production calls | R3/R4 | Native/installed/schema/Word |
| A5 | Same-count rearranged owners, stale/foreign/mismatched source or relationship graph | No broad pairing authority or lower equality waiver, actual guarded public refusal/atomicity retained | Public producers and checked readers | R5 | Current negative outcomes pending |
| A6 | Run/Word/Character and applicable ignore flags/stories | Existing mode-specific behavior and Field work, no skipped second read even for ignored signature formatting | Guard/projection/related | R4/R5 | F291/F294 unchanged controls |
| A7 | Actual text or graph edit, unchanged control, both independently reopened pending revisions | Correct actual revision kinds/counts, both literal resolved destinations and zero remaining revisions where promised | Compare/resolve/save | R6 | Installed/native final acceptance |
| A8 | First/second read, graph normalization and late publication failures | Real original type/message/priority, BOTH mandatory read paths, Field construction/work and caller atomicity | All | R5 | No invented constructor measurement |
| A9 | Zero/one/eight drawing-bearing related roots and sparse marked properties | Honest added related COW cost, lazy untouched roots and F298 marked-only count retained, no unreviewed budget increase | Related and cleaning | R7 | F286/F294 timing/RSS union |
| A10 | Qualified namespace aliases, opaque metadata and incompatible foreign lookalikes | Preserved or originally refused without generic normalization or data loss | Body/related/field/control | R2/R3/R5 | SDK/Word and raw source checks |
| A11 | VML beside Field and drawing-free Field controls | Actual current distinction recorded, no claimed shared cause/fix without evidence, no regression to accepted VML | C13 scope | R2 | Any independently established new cause routed before completion |
| A12 | Final identified fixed source and all public outputs | No analysis docPr0 or graph signature leaked, relationships resolve, 49baseline/seven samples unchanged | Native/Python/CLI | R6/R7 | Full verification/SemVer/CI/F286/Word union |

## Test matrix

R1 to R7 are proposed regression functions in existing test carriers, not executed results. Fixture construction uses literal source plus a real generated image/chart/relationship seed, never dangling guessed IDs as an accepted premise.

| Case | Combined modes/states | Expected result or control | Wrong repair rejected |
| --- | --- | --- | --- |
| R1 `drawing_field_guard_keeps_source_model_for_both_reads` | Inline and anchor, real media graph, drawing in Begin run, changed and identical text, Run/Word/Character | Admitted literal/parsed premise, actual old correlation refusal and fixed comparison, real normalized signature | Skipping second read, normalizing source_model, not normalizing analysis |
| R2 `field_boundary_drawings_keep_physical_grammar` | Begin/End sharing versus separate runs, complete/incomplete/nested complex field, drawing-free Field and VML controls | Supported rows compare correctly, malformed rows keep real refusal, no same-cause VML claim | Relaxed shared-run/Field equality, broad raw fallback |
| R3 `related_drawing_fields_use_their_own_graphs` | Header/footer, comment, footnote/endnote, nested control/table and textbox as actually admitted | Source owner/root/part/bindings correct, same rId with distinct targets does not compare as same graph | Use main-part graph, false same-count pairing, wrong note root |
| R4 `source_property_projection_follows_derived_owner_paths` | Sparse empty marked properties before/inside/after drawing roots, same-count rearrangements, ignore_formatting/fields/whitespace/textbox/stories | Exact original source property identities reach corresponding analysis paragraphs, untouched neighbors unchanged | Index count treated as certificate, analysis-pointer lookup, mixed traversal domain |
| R5 `drawing_field_guard_preserves_checked_failure_order` | Wrong source/owner, missing or external graph, malformed Field/namespace, earlier and later resource/refusal | First actual Result and caller atomicity, genuine second read and its errors retained | Reuse first snapshot, skip read/construction, clear errors, normalize raw source |
| R6 `drawing_field_revisions_preserve_both_destinations` | Real text/media/chart edit and identical controls across granularities and actual public Native/Python route | Actual pending revisions, no analysis IDs leaked, independent Accept and Reject/save/reopen/recompare destinations | Diagnostics-as-count, normalized IDs published, only Accept tested |
| R7 `drawing_field_projection_retains_lazy_clone_controls` | 0/1/8 actual drawing-bearing related roots and mixed no-drawing/marked paragraph roots | Exact clone observation transcript and work units, F298 existing test unchanged, no eager whole-story copy | Claim new clone free, detach all slots, weaken marked-only assertion |

This is a bounded risk matrix, not all permutations. R1 retains the unreduced shared Begin case, all three modes and real relationship ownership. R2/R3 retain C13's VML/End/related/missing controls even when the same defect is not yet proven there. Ignore flags must be exercised at actual public inputs, not only private signature helper calls. Any early admission/route failure leaves later outcomes unqualified. No donor90 pass claim or skipped-read result becomes local evidence.

## Rejected alternatives

- Skip the second checked read or reuse the first snapshot. It removes mandatory Field construction/work and error behavior.
- Correlate the normalized model to original raw bytes, or rewrite raw IDs into normalized form. Both confuse analysis values with physical Source authority.
- Weaken lower Field/shared-span equality. It would accept modified physical ownership outside C13's demonstrated correspondence.
- Pair arbitrary models by paragraph count. Only the closed clone/normalization/projection chains above preserve the actual traversal.
- Add a cached map, debug getter, public operand type or lower cfg export. None is required for this bounded private argument correction.
- Eagerly deep-clone all related paragraphs or claim the required new clone costs nothing. Both bypass the existing F298/F286 contracts.
- Adopt PR450 refusal or donor skipped-read90 successes as this story's behavior. The registered repair needs actual current evidence and all complete controls.

## Test plan

The sole test gate is **regression**. The current source-bound Native and scoped results are recorded in the local preparation checkpoint below. Historical failed and unperformed observations retain their original qualification limits.

| Timing | Category | Test | Asserts |
| --- | --- | --- | --- |
| Exact current Base before product edit | regression | R1 tests-only in existing comparison.rs or regression_test.rs carrier | Genuine admitted current-source correlation RED, not compile/setup error, with literal raw/model/graph premises |
| Fixed source | regression | R1 to R7 plus unchanged `fx298_cleaning_copies_only_marked_paragraphs`, `empty_property_source_projection_checks_opaque_identity` and F298 guard-inspection clone control | A1 to A11, both real reads, owner traversal/property and COW controls |
| Public fixed | integration | Same-input Document.compare/compare_with_options, story_revisions, accept_all/reject_all, save/reopen and repeat comparison | Actual pending/resolved destinations and relationship identities, not diagnostics alone |
| Installed local consumer | regression | Existing Python test_core.py carrier with same frozen Native fixtures and public compare flags | Actual installed package/source/interpreter/extension provenance, real revisions and both destinations. No new test file |
| Meaningful mutation | regression | Compiled same-carrier mutations restoring analysis operand for snapshot, passing source as analysis, skipping second read, crossing owner property slots, eager cloning, wrong graph owner, publishing analysis IDs | Named actual assertion/work/refusal failure, setup/compile failure not killed mutant |
| Scoped completion | workflow | `/microscope F-X385 --working`, `/verify --scoped F-X385` | Actual source/artifact/semantic outcomes, 0defects/smells/nitpicks, HLD/prose/drift |
| Final integrated sprint | oracle/golden/resource | `/verify --full`, immutable49hash/seven samples, SDK Office2019/2021 MaxErrors0, Word16.115, installed Python3.9/3.12/typing/CLI, three-host SemVer, authorized hosted CI, F286/F294 resource campaign | Final union, no separate per-worker whole suite or timing/native claim |

Use exact Rust1.97.1, `--locked --offline --jobs 2`, stack8388608 and exclusive per-tree targets. Pin profile/source/config/artifact/case outcomes with finite serial supervision, actual waits/first errors and archive-before-overwrite. No new build profile, relaxed performance budget, false freshness or baseline re-recording.

Existing clone and word-part parse observations are used only within their actual callable scope, with begin/end ownership respected. Read counts or elapsed time do not prove hidden Field constructors. Retain BOTH checked callsites in the source audit, exercise actual Field grammar/construction and late refusal, and retain any unmeasured constructor/allocation effect explicitly until adequate existing evidence is available. The new related clone cost must be reconciled with unchanged F286/F294 requirements before completion.

## HLD impact

- `docs/hld/03-architecture.md`: distinct source-faithful versus analysis model ownership and same-call lifetimes, with no new Source authority.
- `docs/hld/04-opc-and-packaging.md`: checked source correlation through normalized drawing graph analysis, actual raw/relationship preservation and staged publication.
- `docs/hld/10-bindings-spec.md`: unchanged public comparison/ignore/resolution semantics and source-qualified supported drawing/Field boundaries.
- `docs/hld/12-testing-strategy.md`: C13 old/fixed, all-mode/owner/Field/graph/error/clone and installed/native qualification with explicit observation limits.
- `docs/hld/14-development-backlog.md`: reconcile F385 implemented mechanism and unresolved final evidence without donor or scope reduction credit.

All five intent files are implemented and independently reviewed. They describe current intent, without a history section. Integrated acceptance remains pending.

## Risk routing

| Matched trigger | Reading | Added obligation |
| --- | --- | --- |
| Parser/serializer and shared source correlation | HLD04 checked ownership and HLD06 sequence/raw preservation principle | Both real checked reads, complete Field grammar, source error order, exact raw/namespace and final schema/Word |
| Shared consumers and compatibility/ordering | Design validation and differential-testing composition | All seven callsites, body/related/public mode/ignore flags, same actual physical owners and both destinations |
| Cached/read facts and clone projections | Architecture and differential-testing publisher coverage | Closed transformation/traversal proof, wrong source/owner and late errors, no first-read reuse or same-count authority |
| Performance and bounded memory | F298/F286/F294 and verify artifact/semantic rules | Existing clone/parse observations, real new related COW cost, unchanged marked-only test and final ratios/RSS debt |
| Binding consumers | HLD10 | Actual installed public comparison/resolution plus final typing/WASM/CLI union, no new binding surface |

No new units, numeric tie, public API, dependency graph, flag, trait, generic, module or external oracle claim. Existing unsupported VML/Field paths are investigated, not normalized into success. Final riders are integrated once and never replace local regression.

## Hash harness

Expected unchanged for all49entries and seven samples. No baseline re-recording. The intended behavior change is acceptance of source-corresponding drawing/Field input whose analysis values formerly invalidated the second correlation, while genuine refusals and serialized source semantics remain. Any intentional behavioral commit must label that reviewed delta, with Tests/Harness trailers. Any unexplained XML/relationship/pixel/sample delta blocks completion.

## Implementation checklist

- [x] Actual independent full contract pass1 is clean, INT approval recorded under Q137.
- [x] Recheck current Source pins, pending/claimed state and F291/F298/F294/F286 contracts before implementation.
- [x] Prepare actual admitted current C13 RED with real graph and complete raw/model premises, no donor execution.
- [x] Change exact private signature, three production calls and four existing unit calls, preserve both checked reads.
- [x] Prove source/analysis physical traversal through actual normalizers, GuardProjection, sparse owners and real containing table/control clone cases.
- [x] Preserve downstream analysis and original-model Field/shared-root consumers through actual body, related, option and destination regressions.
- [x] Pass Native R1 to R7, applicable F298/F390 preservation controls and twelve meaningful sensitivities, retaining original M07 survivor and M07R None separately.
- [x] Reconcile actual related clone and parser windows with source-bound limits. Hidden Field constructors, timing/RSS and stronger resource claims remain unqualified.
- [x] Implement exact five-file HLD intent and obtain clean cumulative microscope4 plus exact lint-only applicability.
- [x] Pass scoped formatting, strict rdocx and strict rdocx-py lint, prose/adapter/diff gates and source-bound local regressions.
- [ ] Run the named focused installed Python consumer against the actual fixed extension, with its imported artifact identity, as part of integrated installed qualification.
- [ ] Complete Root integration and the named sprint-final checks, including full suites, native Word/schema/hash/resource/compatibility/CI/SemVer acceptance.


## Open questions

| ID | Affected F-IDs and A-IDs | Decision and recommendation | Status and answer/source |
| --- | --- | --- | --- |
| Q-S961-INT-137 | F385 A1 to A12, intake C13 | Separate source-faithful and analysis operands, retain both mandatory reads and full C13 controls, no weakened lower equality or source authority | INT registered/adopted bounded design direction. INT approved this complete mechanism after actual clean independent full contract pass1 |

No question is returned to the absent user. Current-source RED, exact traversal under all accepted host projections, related COW cost, VML cause, real Field construction/error effects and installed/native acceptance are factual blockers, not presumed successes. If an actual consumer needs a new public/provider contract or arbitrary model correspondence, stop that expansion and return the concrete issue to INT. Do not silently reduce C13 or ask a first snapshot to certify later analysis/source pairing.


## INT approval and contract closure

INT approves the proposed source-faithful/analysis operand mechanism under the standing user ruling for Q137 after actual nonauthor full contract pass1,0defects/0smells/0nitpicks. Report SHA256 is70bc1a87cb69d0759cb768108fbd26d599fbd51eb9551fcc6c9c7dafa1466294, assessing draft34e7c61a and all12acceptance rows. Root read the complete plan, source seams and review. This approval changes no callable, traversal, cloned-owner policy, consumer, test, source/read/error/resource boundary or HLD impact from that mechanism. Current-source RED, Rust/Field/COW proof, all VML and downstream public outcomes, installed/native qualification and all completion gates remain unperformed. The global sprint draft-design gate remains before new product implementation. No claim, Source change or acceptance is recorded.

## Current implementation Base and first local gate

Claimed Base7ce94f4b1a4d0be06ba8b3507240689c5b6d4a59 on work/f-x385-codex includes integrated F390 comparison66f5 and canonical F359field18db. The approved source/analysis split remains private and unchanged. Current production calls are9912/10112/10128 and unit calls36366/36376/37082/37110 before the new test insertion. Both mandatory snapshots, property lookup and the F390 Postcondition bookmark helper must use the true source_model and those same original snapshots. Only the existing cleaning/signature copy uses analysis_model. The new F390 no-op and its genuine cached-role7 control remain preservation consumers, not correspondence authority.

The first tests-only R1 gate uses normally opened public inline and anchored image seeds, retains their actual package relationship/media graph, and moves the real drawing into the same physical run as complex PAGE Begin. Twelve cases cover both forms, Run/Word/Character and unchanged/changed leading text. Each actual input must prove its normal complex Field, physical shared group, live graph and successful faithful source snapshot before the actual guard and public Results decide required success. Every independent case has a recorded ledger. Setup errors supply no semantic RED. No donor code runs, no source field/equality/read is bypassed, and no production operand changes until INT accepts genuine current RED. Drawing-free/VML and R2-R7 controls remain mandatory later work, without a shared-cause or coverage claim from this first batch.


### Q-S961-INT-1194, Format the baseline guard results for diagnostic JSON

Register this S96.1 tests-only compile finding under F-X385. The actual first baseline LIB child53925 exits101 with all239 source/configuration guards exact. The compiler JSON reports one E0277 at comparison.rs:37317 because the diagnostic guard_results value is Vec<Result<usize,String>>, whose Result lacks Serialize under the current dependency configuration. Catalogue and body are unvisited. No input admission, first snapshot, guard, public comparison or semantic RED is earned.

INT adopts formatting the actual guard Results as diagnostic strings only at that JSON output boundary. Keep the original typed guards vector and every later Result predicate, case, setup ledger, expected success, atomicity and custody assertion unchanged. Do not add serialization traits, dependency features, macros or product changes. Preserve the complete source17 packet and failed actual runtime, then freeze the exact tests-only successor and run the same fresh LIB, exact catalogue and affected body once. No automatic101 credit, skipped read or fixture weakening is permitted. Production implementation still requires a genuine qualified RED. All later local and final gates remain pending.


### Q-S961-INT-1195, Keep complete-owner and inner-body selection contracts distinct

Register this S96.1 baseline fixture defect under F-X385. Actual baseline2 LIB74339 and catalogue75125 pass, then BODY75155 exits101 with all239 source/configuration/artifact guards exact. All12 cases are attempted and fail the physical-paragraph setup check, with zero completed cases or deciding CASE events. Independent runtime review38bea91c confirms the current helper contract: main_body_source returns inner content, while direct_word_element_spans_in_scope selects direct children of a complete owner under its added scope. The frozen test uses inner body for sectPr at comparison.rs:37094 and p at37146. Its complete-paragraph run query is correctly shaped. No product semantic RED is earned.

INT adopts a tests-only whole-owner correction for BOTH wrong calls. Select the actual full Word body envelope and bind it to the captured main_body_source inner interval and inherited/local namespace context, or use the existing qualified inner-story spans for paragraph selection. Preserve every actual seed section byte and original document/body context when replacing body content. The section query also needs its proper complete owner, even though this attempt observes only the later paragraph failure. Validate namespace-qualified owner identity, complete ranges and zero/one section disposition, rather than guessing an index or silently dropping the section. Keep the correct full-paragraph run query, real media graph, shared complex Field, all12 cases, typed guards, first snapshots and original assertions.

Preserve Source14 and all37 actual runtime payloads. This is ordinary existing-helper fixture repair, with no product/parser/reader/Source policy change, no fabricated owner and no weakened success expectation. Freeze the exact successor and run the same fresh LIB, exact catalogue and affected body after the current Rust lane is free. Report another actual setup frontier before repair. Production implementation remains forbidden until genuine qualified RED. No extra design or confirmation-source review cycle is required for this API-operand correction. All later local and final obligations remain pending.

## Current core implementation checkpoint

Root adopted independent baseline3 report517a0c72 atb4fe2354. All24 actual faithful first snapshots succeeded. All24 direct guards failed split-field correlation, six changed public inputs failed it atomically and six unchanged public inputs remained positive with0revisions. Actual12case setup/completion qualified, while earlier compile and inner-owner fixture failures retain their exact separate epochs.

The implemented core now passes distinct source_model and analysis_model at all3production plus4existing unit calls. The second mandatory body snapshot, source property walk and F390 postcondition bookmark helper use true source_model/original snapshots. The existing cleaning clone derives from analysis_model. Both related paths retain actual faithful models and one ordinary shallow same-call clone normalized at the old operation position against the actual physical owner graph. No read/Field/equality/error/Source or downstream producer is bypassed.

The first affected batch is R1 plus existing F298 guard inspection/marked-only cleaning/opaque property and F390 namespace/no-op/inventory/projection/property controls. It is a core qualification step, not complete R2-R7 or feature acceptance. Actual related-root clone transcripts, full Field/raw/late-error/property/related graph/destination matrices, focused installed consumer, meaningful mutations, microscope/scoped/integration and all original final riders remain pending. Existing clone rows measure actual document/body/root payload copies, including containing table/control copies. Facade parser events do not count hidden Field constructors or all source scans.


### Q-S961-INT-1198, Qualify the drawing fixtures with valid PNG payloads

Register this S96.1 fixture-data finding under F-X385. Ordinary data-only checks preserved in PNG-PRECHECK-FAILURE.json bind current unrun source69ddbffd and the unchanged earlier R1 bytes. The original69-byte R1 and new shared seed have IDAT CRC9edd2271 versus actual67f0f7e7 and fail the zlib data check. The new68-byte alternate also has a bad IDAT and misframed final chunk. Current source citations are comparison.rs:38249,37033,37612. Native header admission and earlier Source/Field/graph/public Results remain actual observations, but these bytes do not establish the promised valid-image premise. No product or image-decoder defect is inferred.

INT adopts two deterministic valid one-pixel RGB PNG fixtures, constructed from explicit scanline pixels and proper IHDR/IDAT/IEND lengths, CRCs and zlib data. Independently validate complete framing, every CRC, decompressed row length/filter/pixels and image dimensions before installing literal arrays. Existing test_core.py one-pixel generation is a source pattern, not code to import or execute. Change only the owned F385 fixtures and exact affected expected media bytes, preserving all typed Source/Field assertions and core production.

Preserve every earlier epoch and the complete current unrun matrix. Requalify valid-image R1 RED on the exact old baseline3 product source with only its R1 PNG corrected, then restore the exact current core plus corrected matrix and qualify affected GREEN. This is a finite two-LIB campaign. The old-product epoch uses the preserved baseline3 file without new matrix/private-signature dependencies, rather than forcing new API tests to compile against old signatures. Its entire non-R1 product and prior tests remain exact66f5. The new epoch uses the unchanged current core and corrected owned fixtures. Freeze both full images, inverses and source/config guards, and restore current source on every exit. No old private signature fallback, expectation weakening or baseline recording. Unaffected eight preservation bodies remain reusable by exact function/product applicability. All later story and final gates stay pending.

### Q-S961-INT-1200, Classify the warm compiler origin by its actual GREEN results

Register this S96.1 request metadata finding under F-X385. The immutable Q1198 source49 REQUEST points to core runtimee4bc2b1f and225 payloads but retains an earlier warm_origin_kind description saying genuine accepted RED. Actual core runtime has19 directly waited zero exits, with repaired R1 and eight preservation passes. Its PNG validity limits remain explicit under Q1198. The actual old/current campaign and source image hashes are unchanged.

INT corrects that one classification in the separate Root execution grant: this is authenticated core GREEN compiler/cache origin with the previous valid-image limitation, not predecessor RED. Preserve original source49 and REQUEST bytes. Actual source/configuration/artifact joins and all19 old outcomes govern reuse, never the descriptive label. The separate OLD valid-image R1 phase must still establish fresh qualified RED. No code, command, source role, test expectation, restoration or extra execution changes. No additional source or confirmation review is needed for this factual correction.

### Q-S961-INT-1202, Compare the actual case roster with its ordered expected names

Register this S96.1 finding under F-X385. Actual valid-PNG native1 RUNNER.py:101 compares attempted and completed case-name arrays directly with integer12. OLD LIB and catalogue exit0 and OLD R1 exits101 with all twelve cases qualified, but this controller predicate fails before all seventeen CURRENT commands. The finally restoration returns exact CURRENT ca095592 and all240 guards remain exact. Independent runtime review records the defect and the genuine valid-image predecessor RED.

INT adopts a CURRENT-only continuation after correcting cardinality and independently constructing the exact ordered twelve-case roster. Require distinct names, empty setup failures and all actual per-case snapshot, guard, public-result and atomicity conditions. Preserve the failed controller and complete original runtime. Do not replay OLD or claim any CURRENT outcome. Run only a fresh CURRENT LIB, eight exact catalogues and eight bodies under the same source and configuration guards. Independent guarded body failures may continue, while compilation, catalogue or guard failures stop dependent execution. Full microscope and remaining story gates stay pending.

### Q-S961-INT-1204, Bind the current continuation to its own grant and sealed startup

Register this S96.1 controller readiness finding under F-X385. Current-only prep1 RUNNER.py:7 still selects the old Q1198 twenty-command grant, and line61 copies it without validating the new seventeen-command authorization. Fallible startup source, ledger, environment, membership and warm-artifact checks also precede the controller sealing boundary at line112. No continuation child has run and no product finding is inferred.

INT adopts a separate current-only grant bound to the actual source49 and corrected preparation manifest, with approved authorization, exclusive Rust lane and exactly seventeen commands. Validate it before any target identity or child execution. Move fallible startup qualification and warm-artifact validation into the existing final sealing boundary, preserving false-grant rejection before execution and final RESULTS plus manifest on startup failure. Preserve prep1, saved OLD evidence, current product and all test predicates. No OLD replay, extra command or confirmation review cycle. Inspect the corrected controller directly and then execute the finite affected batch. No formal status change.

### Q-S961-INT-1205, Supply the actual document container to the text-box signature consumer

Register this S96.1 test-premise finding under F-X385. Actual CURRENT BODY3 completes five related owners but the TextBox private signature call fails with comparison expected a Word document root. Frozen comparison.rs:37849-37873 extracts txbxContent and supplies it to normalized_story_part with ComparisonStoryKind::TextBox. The actual root contract at comparison.rs:749-757 and10094 requires the document container for that kind. No TextBox public comparison result is reached.

INT adopts supplying the actual full document bytes and owner to that private consumer, following its existing production contract. Retain separately verified physical text-box identity, own graph, opposite graph and normal read premises. Do not fabricate a document wrapper around the fragment, change the helper contract or waive TextBox public and destination checks. Preserve all source/configuration guards and actual outcomes. All remaining local, review, mutation and final gates stay pending. No formal status change.

### Q-S961-INT-1206, Prove the edited Field input before testing the ignore option

Register this S96.1 test-premise finding under F-X385. Actual CURRENT BODY4 stops at comparison.rs:38056 when ignore_fields=false yields zero revisions. Frozen comparison.rs:38036-38056 changes the package main-part bytes and calls Document::to_bytes before normal reopen, without proving the final physical or typed Field result contains2. This unqualified input delta cannot establish an option-policy product defect. The earlier four property-order and formatting cases were reached and remain actual observations.

INT adopts constructing the changed input through the existing normally read package fixture path or the existing supported edit API, then explicitly verifying the final source, typed Field instruction/result and original-versus-edited difference before comparison. Preserve the promised false/true option discriminator and both actual output checks. Do not weaken the expected nonzero revisions or infer the edit from an attempted package write. Preserve the failed epoch and then run the remaining whitespace and ignored-story checks that were not reached. Preserve all source/configuration guards and actual outcomes. All remaining local, review, mutation and final gates stay pending. No formal status change.

### Q-S961-INT-1207, Use an actual graph-normalization failure premise

Register this S96.1 test-premise finding under F-X385. Actual CURRENT BODY5 reaches both contradictory-source and second-reader error checks, then comparison.rs:38180 expects an error after changing an image relationship type to chart. normalize_drawing_relationships returns Ok. Its existing chart_relationship_signature at comparison.rs:2363-2420 hashes the target bytes, content type and closure, so this relabel alone need not fail. The test has not supplied its required normalization-error premise.

INT adopts a concrete existing chart-graph error input such as an external chart relationship that the existing helper explicitly rejects. Assert the real changed relationship and a faithful successful first snapshot before observing the actual normalizer error. Then require guard_source_body to preserve that real error and the earlier contradictory-source error to retain priority. No product normalizer change, decoder expansion, guessed error or assertion weakening. Remaining malformed namespace and alias controls must actually execute. Preserve all source/configuration guards and actual outcomes. All remaining local, review, mutation and final gates stay pending. No formal status change.

### Q-S961-INT-1208, Independently qualify the installed drawing and Field consumer

Register this S96.1 local Python consumer oracle finding under F-X385. Frozen source49 test_core.py.fixed:26565-26580 checks nonempty revisions and derives the expected resolution count from that same pending revision collection. It does not independently assert promised revision kinds/counts, retained complex Field structure or nonzero drawing identifiers. Its existing body-image helper observes media bytes. The new consumer has only syntax validation, with no installed execution, so no runtime product failure is inferred.

INT adopts explicit independently specified pending revision kinds/counts for each literal input and mode, plus physical complex Field instruction/result and nonzero drawing identity checks on actual admitted inputs and both reopened destinations. Verify the actual owner relationship and expected media custody rather than decoded text alone. Preserve current Before.1/After.1 literals, both accept/reject choices, edited-input preservation and genuine repeat comparison. Bind any consumed Native export to its actual fixture and mode. R1 and R6 have different Character counts for different inputs, so do not transfer a number without that join. Do not derive expected outcomes from the same pending collection, add a new binding API or claim installed coverage from AST validation. Use the existing test carrier and existing callable APIs. No formal status change.

### Q-S961-INT-1209, Borrow the containing owner through its actual shared slot

Register this S96.1 implementation finding under F-X385. Actual affected9 LIB child27464 exits101 with three E0308 diagnostics at comparison.rs:37464,37466,37467. The new containing-owner test matches indexed &Arc<BodyContent> directly against BodyContent variants. No test executable, catalogue or body is reached. Runtime17 manifestd63aa2e8 preserves the failed epoch with exact240 source and configuration guards.

INT adopts as_ref on the two actual indexed shared-slot operands before matching the same Paragraph, Table and ContentControl variants. Add no clone, allocation, model mutation or alternate admission. Preserve the failed source/runtime and every test assertion. Freeze the exact successor before the same unperformed nine-command batch. No product acceptance or formal status change follows.

### Q-S961-INT-1210, Remove unused mutability from the Field characterization result

Register this S96.1 implementation finding under F-X385. The same actual compiler child reports unused_mut at comparison.rs:37217, Ok(mut d), in the existing incomplete-Field characterization result formatting. story_revisions borrows the value immutably. This is an actual warning, not strict lint success or a semantic failure of the characterization.

INT adopts removing only mut from this existing binding. Preserve formatting, actual call and every assertion. Record the old/new token-only applicability proof. The earlier R2 execution retains its unchanged semantic input and expectations, so no extra body replay is needed solely for this redundant mutability correction. Final strict lint and full feature gates remain due. No product acceptance or formal status change follows.

### Q-S961-INT-1211, Bind the private text-box graph oracle to its actual inner source

Register this S96.1 finding under F-X385. Actual native3 R3 TextBox reaches comparison.rs:38018 and fails wrong-owner signature inequality after five related owners and ten literal destinations pass. The full-main-document normalized_story_part request at comparison.rs:38000-38023 is not the production inner-textbox adapter. Its real related-part topology is at2520-2569 and10094-10137. Equal signatures from that private topology do not establish a product graph-owner defect.

INT adopts moving ONLY the TextBox wrong-owner discriminator to the actual qualified inner-textbox source/model/namespace adapter and containing physical part. Retain the real correct-versus-opposite graph premise, faithful source/analysis correspondence, public comparison and both literal destinations. Do not alter normalized_story_part semantics or public admission to satisfy the private assertion. Preserve the failed epoch. Apply this source repair after the unchanged-artifact diagnostic below. No formal status change or feature acceptance follows.

### Q-S961-INT-1212, Capture the actual public text-box acceptance mismatch

Register this S96.1 finding under F-X385. The separate native3 R4 public nonignored TextBox comparison fails at comparison.rs:38302-38323 with comparison acceptance does not reproduce the edited stories at body story item[0]. It occurs after valid normal inputs and passing Field, whitespace and ignored-header controls. The exact candidate/accepted/edited signatures and source scopes were not captured, so cause remains unclassified. This is an actual failed required public result, not an established namespace, identifier or producer defect.

INT adopts one retained execution of the exact existing R4 selector with only RDOCX_POLICY_DIAGNOSTICS=1 enabled. Reuse its authenticated current artifact and exact positive catalogue from native3, with unchanged source and all240 guards. Capture existing guard_input and global_guards records, actual candidate XML/model and accepted/edited/rejected/original signatures. No new instrumentation, compiler, catalogue replay, Source read or product fix is authorized before interpreting that actual mismatch. Preserve child failure101 and make no normal-gate GREEN claim. Acknowledge this read-only diagnostic in progress while keeping worker plan/source frozen, then reconcile all adopted plan sections in the later source phase. Root will adopt the concrete causal repair after the new evidence. No weaker guard, dropped TextBox requirement or guessed cause. No formal status change or feature acceptance follows.

### Q1212 causal disposition, project only the recorded host body on the analysis copy

Actual retained diagnostic24 manifest596b7b3e and independent causal review2ba57047 isolate the default formatting-preserving guard. The two nested compared content strings agree in both directions. The outer compared content duplicates nested Field instance identities and drawing IDs through its Drawing Debug value. This is not merely excluded field_observations. The existing source-qualified GuardHost.bodies already retains the actual nested content, graph and source guards. Actual candidate XML retains both complete hosts and Field/text. No producer content loss was observed.

INT adopts applying the SAME recorded, source-qualified host-body clearing to the already existing analysis copy when formatting is preserved. Keep the current inspection behavior when formatting is ignored. Preserve outer drawing properties, qualified opaque envelope and separate recursive GuardHost equality. Do not strip Debug strings, weaken GuardItem equality, modify physical IDs/output/source, omit either mandatory source-model read or add a parser, Source credit, whole-story clone or arbitrary correspondence fallback.

Separate actual host writes from hyperlink-only inspection writes. Observing normalization and its existing first errors remain in their original order. The default formatting-preserving apply walk must clear only recorded hosts, without enabling hyperlink-format inspection changes or adding a second hyperlink-normalization call. Detach only an actual slot whose permitted projection writes. Keep ignore-formatting=true behavior and untouched slots unchanged. Update the existing approach/test contract for this source-backed decomposition before verification. Test actual TextBox public/literal destinations in both formatting modes, ignored and nonignored cases, and the affected F298 guard-inspection clone control. Apply Q1211's actual inner-adapter private graph discriminator in the same coherent source phase. Preserve all earlier actual failures and qualify the fixed source before any completion claim.

### Q-S961-INT-1214, Capture the accepted text-box repeat-comparison frontier

Register this S96.1 lifecycle finding under F-X385. Actual native4 finite7 waits all seven children with exact240 guards. R4 passes all four formatting/ignored-TextBox combinations and F298 preserves its exact clone control. R3 now completes the actual inner-graph discriminator and initial TextBox public comparison, both resolved literal text/media/opposite-graph destinations and the rejected repeat. After the accepted literal destination record, its repeat public call returns Ok but creates revisions, failing comparison.rs:38147. The formatting-ignored TextBox case is not reached. Runtime68 manifest76c8fa63 preserves this later frontier. No cause is inferred from the successful initial guard repair.

INT adopts one retained execution of this exact R3 body with only the existing RDOCX_POLICY_DIAGNOSTICS=1 override. Reuse authenticated native4 source23, current artifact and positive CAT1. No compile, catalogue replay, source change, new read or diagnostic framework. Capture actual paired_publications, guard_input and global_guards around the explicit accepted TextBox literal marker and later repeat. Retain actual child101 and every partial positive, with no ordinary GREEN or complete R3 claim. Keep all worker source/plan pins unchanged and acknowledge only in progress until capture. Adopt the concrete causal repair after interpreting the actual repeated candidate and input correspondence, without weakening the no-revision requirement or changing equality broadly. No formal status change.

### Q-S961-INT-1215, Limit the repeat diagnostic to existing event callables

Register this S96.1 diagnostic request metadata finding under F-X385. Current frozen comparison.rs.e0d has paired_publications at28538, guard_input at9828 and global_guards at1663, but no projected_run_inputs event. Q1214's proposed event list included that unavailable literal. No execution or capture was claimed from it.

INT corrects Q1214 to capture the actual existing events only. paired_publications already carries original/derived models and left/right raw/scoped/parent source frames for the intended input join. Preserve all actual policy records and disclose the absent event. Add no hook, reader, Source instrumentation, new resolver claim or extra execution. This is a request clarification, with all240 worker source/plan pins kept unchanged during the retained diagnostic. No formal status change.

### Proposed Q1214 closure, current-frame unchanged text-box publication

This amendment is proposed for independent contract review. It is not a product grant, approval or executed result. CPP remains e0d3632cdaed70abe71f67158daca4137b3dd188799141cb32bd85708ce33113. Actual diagnostic25 manifest54eddb40 and causal review5527f618 remain immutable. The accepted repeat has two new revisions even though the actual compared paragraph sources differ only at outer anchor docPr11/9 and inner inline docPr12/10. No paired_publications event is reached. This proposal addresses only that unchanged main-story host, before atomic-run alignment. It does not change general barrier matching, F384 equivalent resplitting, F387 formatting tracking or Q1167's single direct-docPr publication proof.

#### Concrete private forwarding and lifetime

Add one private operand to existing compare_body at comparison.rs:12886: graph_documents: Option<[&Document; 2]>. The normal main-body production call at :1441 passes Some([&original, &edited]). Those are the same actual prepared documents whose main-part body slices, bindings and freshly parsed source models this call already supplies. They are borrowed only through compare_body. The generic compare_story_inner_impl call at :2938 and the five existing unit call sites at :30887, :31291, :31802, :43440 and :43894 pass None. No Metadata lifetime expansion, public API or document clone is required. A nested generic frame therefore cannot reuse its parent's preparation facts.

After BOTH existing SourceSnapshots::body calls succeed and after the unchanged bookmark inventory loop, compare_body may build an owned private MainTextboxIdentityContext in this same frame. The record contains the two actual main-part names, by-side eligible root paragraph keys with their original body indexes, and a set of positively equal image relationship IDs. It lives only in SourceSnapshots while this exact frame is pushed, and drops on the existing pop at :12930. It supplies analysis facts, not a Source receipt, permission or general relationship cache.

The builder first cheaply checks actual borrowed model shapes. With no eligible Word text-box paragraph or no pair of actual main-part body slices it produces None, before media comparisons or temporary model copies. For Some, require each passed body source to be the actual borrowed subrange of that document's current main package part, using checked pointer subtraction, extent and byte equality. This supplements, rather than replaces, the successful mandatory model/source captures and the closed main-call construction. Do not identify an owner from a part name, pointer or string equality alone. Record actual per-side root membership from the two supplied models. A repeated or cross-side root pointer is not a valid pair, even if its bytes match. The no-op uses ONLY metadata.source_frames.last(), never the reverse-search paragraph_source/run_source accessors.

#### Actual graph proof, stronger than a remapped ID

The real remap call at comparison.rs:1318 precedes model/source capture. remap_equivalent_story_relationships :1991 invokes main, related and note owner preparation. Its owner helper :2034 matches image type and target mode with relationship_payload equality at :2090-2105. That Option equality can match None with None, and the first image match does not compare content type. Its collision-safe source and relationship-ID rewriting completes at :2260-2301. Unmatched carried assets are installed later in staging, so the remap result alone cannot certify the new no-op.

Recheck only the candidate inner image IDs against the actual FINAL prepared main-owner relationship collections borrowed above. Each candidate needs exactly one relationship on each side, the same literal ID, IMAGE type and target mode, and both must be internal under the existing relationship_is_internal predicate. Resolve each target with OpcPackage::resolve_rel_target using its actual owner. Both package.get_part calls must return Some bytes, both actual content types must be Some and equal, and the complete media bytes must be equal. Missing, external, duplicate, unknown-type, differing MIME or differing payload rows are not recorded. Do not use relationship_payload(None), a digest alone, a guessed filename or a carried-but-not-installed resource as proof. Root/inner hyperlinks, charts and link_id are outside this narrow candidate.

This read-only recheck occurs only after the two mandatory captures, returns optional analysis facts and introduces no public error. It neither changes the remapper nor retries an old error. Compare_body receives the actual documents only at the post-remap main call, and the record belongs only to that same current frame. All other callers have no record. Current raw r:embed equality becomes usable only together with this actual positive media/content-type/owner proof.

#### No-op call site and conservative shape

Add private source_qualified_textbox_identity_noop(original, edited, original_source, metadata) -> Option<String> in this existing module, and call it at the start of compare_paragraph :16454 before coalesced_paragraphs_equal and run alignment. It allocates no revision ID, writes no metadata and returns the EXACT supplied original publication only on complete proof. None preserves the existing publisher and its first Result. Do not return a normalized serialization or modify either supplied model/source.

Cheap gates require original_source Some, leaf_capture false, an actual current MainTextboxIdentityContext, distinct original/edited paragraph pointers in their correct side's recorded root membership at the same body index, and current-frame roots/paragraphs/run ownership. Require original_source exactly equals this current original paragraph capture. Reject absent or ambiguous owners, held roots omitted by capture, result_origins/result_ancestors/unproved_result_owners, role7 or any non-root owner path. Reject shared outer run roots, missing actual RunSource.owner matches, projected source slots or foreign/stale frames. A matching older frame is not a fallback.

The accepted shape is one ordinary outer paragraph with one modeled run and one typed anchored DrawingML shape containing exactly one parsed Word text-box body paragraph. It has one actual inner inline image beside the Begin of one complete, nonnested complex PAGE Field, and ordinary text/cache runs. Outer image/chart/link references, alternate/MCE/VML hosts, fallback-only shape.text, additional or nested text-box hosts, controls/tables/revisions, paragraph hyperlinks/comments/bookmarks and unsupported field forms fall through. The inner field has no legacy ffData or nested instruction/result fields. Both Run and ignore_formatting false/true are supported without changing options. Other ignore/granularity policies fall through. This is a bounded positive domain for the observed case, not a new admission or refusal policy for the excluded inputs.

#### Physical census and complete equality

Qualification uses existing source_fragment, NsReader and revision::XmlTree over the TWO already captured current paragraph strings and their already captured raw-root/binding records. There is no CT_Document::from_xml, story_document, Field constructor, Source writer or reader receipt in the proof. Reclosing each recorded raw root with its actual inherited bindings must reproduce its captured paragraph exactly. Missing/duplicate/default, normalization-sensitive or unresolved namespace context declines the optional proof. Require complete effective prefix-to-URI maps equal, with original lexical QName, declaration and every non-ID byte still deciding.

A finite cheap model gate runs first. Then each physical paragraph is checked with the existing strict XML tree and resolved event reader, including duplicate expanded attributes. Correlate its one root run and one outer w:drawing/wp:anchor with the actual typed anchor. Correlate the one selected wps:txbx/w:txbxContent inner paragraph, its ordinary text run, its shared inline-Drawing/Begin physical run, instruction run, separate run, cached-text run and End run to the actual typed text, inline Drawing and complex PAGE Field. Require exactly the existing six physical runs and the reader's three corresponding typed runs, not equal counts without that structure. The instruction/result/flags and physical ordering must match the actual borrowed field. Use borrowed current typed values, never construct a replacement Field or relax its lower equality. Unknown attributes/content may remain deciding literal bytes, but cannot stand in for a missing typed child or valid complete grammar.

There must be exactly two positively modeled qualified wp:docPr elements, one DIRECT child of that outer anchor and one DIRECT child of the inner inline. Each has one unqualified id attribute with a positive u32 decimal value equal to the corresponding actual model value. Require unique IDs within each pair and identical physical roles/order. Reject foreign/namespaced id aliases, duplicate IDs/attributes, extra unmodeled docPr occurrences, ambiguous paths, invalid spans or unmatched typed/source children. At least one of the two actual ID values must differ. The inline embed must belong to the current frame's positive image set. There is no generic search-and-replace of id attributes.

Use existing field::attribute_source_span on those already resolved start tags to locate ONLY their two value ranges. Bounds, order and nonoverlap are checked. Compare the complete two paragraph strings as the three literal segments outside those value holes. Quotes, separators, declarations, root/run metadata, all layout/geometry, outer and inner opaque content, complete Field XML and all relationship spelling remain exact. Any other byte difference falls through, including changed text, cache, instruction, formatting, namespace meaning, media reference or raw envelope.

Only after physical/graph proof succeeds make two temporary paragraph analysis copies. On the two positively correlated typed Drawing nodes only, set doc_pr_id to the same comparison identity and clear their copied raw_xml, whose remaining bytes have already been compared exactly. Preserve every other typed property and namespace binding. Detach only the selected nested text-body paragraph payload if COW requires it. Keep complete Field data, form and source objects untouched. Require full CT_P equality after these exact analysis-only adjustments. Field PartialEq at lower text.rs:8910 ignores private source instance IDs but still compares real instruction/cache/flags/results, which is why the independent complete physical Field census above is also mandatory. Do not compare or rewrite Debug strings, clear Field provenance, use Field equality alone or treat equal paragraph counts as authority. Success returns original_source.to_owned(), not either analysis copy.

All optional reader/qualification failures decline to the old path. No error from a mandatory capture or the old publisher is caught or retried. No proof is allowed to suppress a real text, layout, format, graph, Source-role or opaque change.

#### Actual work and discriminating tests

The new work is explicit: candidate/root-key and relationship collection walks, actual target resolution and full equal-media byte comparisons, two root closure temporaries, two bounded NsReader scans and two XmlTree allocations, checked attribute-value ranges, two paragraph analysis copies and their selected nested COW payloads. Source/model facts remain retained through the call. This is not zero-cost, per-paragraph copying for arbitrary containers, a new quota or stronger bound. No whole story/document is cloned. Existing F286/F294 limits and final reconciliation remain unchanged. Additional reader events do not count hidden Field constructors. Existing mandatory-read source proof and late-error controls remain required.

Add one focused test in the existing comparison test module with real normally read anchored text-box/PNG/PAGE fixtures and the same actual post-remap main-frame path. Positive ID-only pairs in both formatting modes must return the exact original source, leave input bytes/models and allocator IDs unchanged, and complete actual public compare with zero revisions. The existing native4 R3 accepted-repeat failure supplies genuine predecessor RED. A missing future helper is not RED and no old-product compile replay is needed.

Negative partners independently change outer and inner geometry, text, PAGE instruction/cache/flags, field form, formatting, literal opaque attribute/child/entity/quote, namespace binding, media bytes or content type. They must decline this helper and reach their existing actual publisher Result, with public input/rejection custody retained. Add source-role, missing-frame, older-frame-only, swapped-side, repeated-root, foreign run owner, held/result-role7 and leaf-capture negatives through existing real fixtures or clearly labelled private contradictory-frame controls, never as public Source-admission claims. Add unqualified/duplicate/foreign docPr and missing/external/duplicate image relationship cases that have no positive graph row. Do not manufacture preparation rows to make a positive pass.

Retain full R3 seven cases and fourteen independent literal text/media/opposite-graph destinations with saved/reopened BOTH resolutions and zero actual repeat revisions. Retain R4 four formatting/ignored TextBox combinations and the exact F298 guard-inspection0/0/0/1 clone control. The affected new unit plus R3/R4/F298 can share one fresh LIB and four exact catalogue/body pairs after implementation. Preserve all current source/runtime/forensic packets, unchanged earlier case applicability, installed Python, meaningful mutation, microscope, scoped and final riders. Full independent contract closure and Root adoption must precede product edits.

### Q1214 amendment adoption after independent current-frame closure

INT adopts the exact proposed current-frame unchanged-text-box contract reviewed at worker plan4ccc584b and section1f447dd0, with independent contract report67d081af reaching zero defects, smells and nitpicks. This adoption supersedes that preserved section's proposal-only labels. Implementation is authorized only within its exact main-call forwarding, current-frame/source/model identity, strictly positive graph facts, qualified two-ID physical comparison, complete temporary-model equality, exact original publication and named fallback/error/work boundaries. No general resplit, formatting extension, Debug stripping, Field equality change, Source permission or broader publisher exception is approved. All named discriminators, full R3/R4/F298, installed/mutation/microscope/scoped/final gates remain required and unperformed for this amendment.

### Q1220 adopted namespace-only run metadata correction

Independent full working microscope pass1 report1ed792ca finds only existing Q1220/Q1221, with zero smells and nitpicks. Authenticated passive Native8 runtime36 manifest6f41aa38 proves the first outer model gate rejects a legitimate namespace-only rdocxRootAttributes envelope on both sides. Its context/ranges are therefore absent. The printed analysis equality compares two absent Options and supplies no model-equality proof.

INT adopts the review's bounded correction. The cheap model gate may retain aligned, genuinely root-attribute-classified run carriers. Before success, use existing XML primitives to qualify each entire carrier as exactly one empty rdocxRootAttributes element and EOF, with only unique nondefault literal namespace declarations. Require actual position/classification and agreement with the actual correlated physical run's effective scope, through existing publication_parent_at and actual_root_bindings or the equivalent actual resolved-reader facts. Reject malformed, duplicate, nonnamespace, normalization-sensitive, wrong-position and mismatched-scope partners. Do not infer a physical root for a synthetic Field run without correspondence.

Preserve every carrier byte and its order in complete temporary CT_P equality, all existing frame/owner/source/physical census/graph/Field/ID-hole/other-byte checks and the exact original publication. No raw exemption, carrier clearing, extra Source receipt, lower API or equality change is granted. Extra metadata-XML analysis and actual scope work are real costs disclosed in plan/HLD, not zero work or allowance. Implement this with Q1221's true physical negative partners, then qualify the same finite nine-command batch. Independent changed-source microscope, meaningful mutants, scoped/strict and final riders remain due. No formal status change.

### Proposed Q1220 closure, main-owner post-projection outer identity

This is a proposed amendment for independent contract closure, not a source grant or executed result. Production remains comparison19974468. Native9 runtime84 manifestdc3b916a qualifies the complete new90case unit,16carrier and10physical partners, two public positives, R4 and F298. R3 still fails the formatting-ignored accepted repeat. Diagnostic3 runtime25 manifestfb5ee6af joins the explicit true-format accepted TextBox literal at stderr14551 to paired_publications at14613 and new repeat ids1,0. Initial prepared operands have mixed seven/six physical inner runs. Only the actual successful projector outputs both have seven, and those complete2334/2333 byte publications differ solely at outer docPr11/9. Do not widen the earlier six-run source_qualified_textbox_identity_noop or the existing projected_drawing_publications_equal single-direct-docPr policy.

#### Actual branch and operands

Add one private optional specialization only inside paired_run_replacement's existing projected branch at comparison.rs:29278-29321, after both existing publish_run_source calls succeed and before revision_parent_scope or outer revision allocation. Existing exact-byte and single-direct drawing checks retain their order and behavior. Only their declined case may try the new check. Its successful output is the existing original_xml String, with metadata.projected_textbox_noop set as in the current successful branch and no receipt or outer allocation. It does not return an earlier paragraph, a reconstructed run or inserted_xml.

The function already has real original/edited run references, original left_source and mutable cloned right_source, actual whole selections, destination_parent, original_xml, inserted_xml and the actual post-projection inserted model. It already calls project_paired_textboxes at:29246 before either publication. That call owns selected typed-host qualification at:29580-29693, actual qualified inner models/snapshots and source metadata at:29705-29784, recursive comparison and actual resolution/held checks at:29789-29869, and the existing typed-model reconcile/installation at:29950-30021. It updates only the actual selected right physical slots and projected_typed_slots before returning true at:30040-30062. No new model parse, projector invocation, resolver invocation or receipt is needed for the optional no-op.

The existing right_source is overwritten by this real transition. Validate its PRE-projection identity before the call, then revalidate the current main frame and POST-projection selected slot after successful return. Do not reconstruct a before-source from equality with the result. The original model remains unchanged, inserted is already the edited clone, and the left source remains unchanged. Both actual projected publication strings and their derived model are available only after the required work has completed.

#### Narrow current-frame ownership and preparation handoff

Extend existing MainTextboxIdentityContext with a finite owned mapping from each currently recorded eligible paragraph key and body index to that actual outer run pointer. Populate it during the same existing main builder walk, from paragraph.runs[0], without another Source read, document borrow or model clone. The row retains its side. Keep prepared main owner names, positive internal IMAGE ids and exact Some payload/content-type proof unchanged. The existing original and edited document operands remain borrowed only through compare_body and drop on the same frame pop. Every generic caller still passes None.

Revision after Q1222 and independent contract reportc0faf3b5: the actual attributed caller passes locally reconstructed CT_R values, not the rooted models. Their addresses must not be required to equal input model addresses. Origin is provided by the caller's real source-model borrows and its existing unit ownership/selection chain. Full clone equality confirms that chain and never discovers an owner.

Add exactly one optional private argument to paired_run_replacement, after destination_parent and before metadata: `main_origins: Option<[(&CT_P, &CT_R); 2]>`. These are borrowed only for this synchronous call. No Metadata lifetime, owned duplicate model, trait, generic transport or public API is added. compare_granular_paragraph has the actual original/edited CT_P references at:17516, the actual original_units/edited_units, selected left_indices/right_indices and the already reconstructed left/right models at:17941-17955. The GranularAction::Replace caller at:18079 may provide Some origins only under the following closed checks, before the projector is entered.

For each side, require exactly one selected unit index for this singleton outer Drawing domain. Resolve it with units.get(index), require ignored=false and take its existing owner index, then borrow source_paragraph.runs.get(owner). No content, text, pointer or first matching value selects the owner. Require this owner contributes exactly one unit in the complete actual units array and it is that selected index. Thus no dropped, duplicate, ignored, foreign-origin, scalar-split or generated atom supplies the handoff. The source run is the single outer anchored Drawing eligible under the same narrow model shape, so this singleton check covers the actual target without granting arbitrary multi-unit resplitting. Require assembled raw/typed selections equal BOTH the unit's selections and complete_run_selection(actual_borrowed_run), including every ordinal/boundary and Some scalar=None. No None typed selection or scalar subrange is allowed. Require the existing merged passed CT_R equals that entire borrowed source CT_R, including root carriers/properties/content/flags/order. Do not call merge_unit_runs again, canonicalize the clone or drop fields to satisfy equality. A missing or unequal operand yields None, leaving all existing publishing work unchanged.

Provide Some([ (original, borrowed_original_run), (edited, borrowed_edited_run) ]) only from this proved actual caller. The original/edited paragraphs and runs outlive the existing local merged values and the call, and the actual SourceSnapshots entries refer to those same real parse owners. The argument lends them across the call, not across a frame pop. The existing source clones remain separate: incoming left/right RunSource correspond to those rooted owners, while right_source is later mutated by the actual projector. The optional transport neither substitutes the root model for the passed clone nor changes either mandatory source read.

Actual caller inventory for the new argument is finite. The production paired_run_replacement calls at:17366, :20356, :24320 and :24652 pass None. Only the attributed Replace call at:18079 can pass the checked origins above. Existing test callers at:42529, :43445, :49276, :49362, :49476 and :49533 pass None until a focused new test explicitly exercises the real attributed handoff. None means no new specialization, while the existing exact-byte and single-direct policies still run unchanged. This is eleven existing calls, five production and six test calls. No implicit metadata.run_source reverse search can make an untransported clone eligible.

Immediately before the existing projector call, a private optional current_main_projected_textbox_pair helper validates metadata.source_frames.last only. It accepts the two passed clone references, the optional real paragraph/run borrows, both actual incoming RunSource references and complete selections. Require ignore_formatting=true, Run granularity, leaf_capture=false and no other ignored policy. Current root pointer identity applies to the lent paragraphs and their actual .runs[0] borrows: each paragraph key and run key must equal the current frame's actual by-side mapping at the same body index. Require borrowed_run is actually paragraph.runs[0], and passed_run == borrowed_run in full. A copied run without this checked handoff, wrong root borrow, nested/older frame, absent context, swapped or repeated owner declines. Preserve both actual root paths exactly root/body-index, no role7/result/held/shared/ambiguous ownership, actual captured root/paragraph closure and the supplied incoming source owner/raw/scoped/parent/slot/projection fields exactly equal the current frame's immutable RunSource entries keyed by the LENT actual root runs. Whole selections must equal actual complete_run_selection for both lent and passed runs, exactly one typed anchor slot0, no selected raw child or scalar subrange, and no preexisting projected slots.

Use the existing narrow model eligibility for the actual anchored host, one inner paragraph, visible text, one inline image and complete plain-cache PAGE. This checks actual model ownership, not the pre-matcher's six-physical-run census. It may not impose a shared Drawing/Begin physical run before this actual projector, because seven/six is the authenticated input. Keep namespace-only model-carrier validation and the same positive prepared main-owner media set. The optional candidate retains only the two lent paragraph root keys, body index and actual lent run keys for later recheck. The actual source borrows remain the explicit private call operand, and the passed clones retain their own addresses without being mistaken for parse-owner keys. It is a stack-local analysis operand, not a Source certificate, permission or projection receipt. No new Metadata lifetime, public signature, TLS or package/model clone is added.

After project_paired_textboxes returns actual true, recheck the same current frame/context/root/run rows. Require the lent paragraph/run borrows still match that current mapping, the unchanged passed original still equals its borrowed actual source run, and left_source still equals its stored actual entry. The incoming edited clone correspondence was established before mutation. Do not require the actual derived inserted model to equal the pre-projection edited source model. Require right_source.owner remains the actual lent edited run key, projected raw slots empty and projected typed slots exactly slot0. Its actual updated range must match the existing produced right publication under destination_parent. All successful inner projection, mandatory snapshot, significant metadata, held and reconcile checks remain required. No error from them or either publication is caught, retried or replaced. Optional identity qualification errors alone decline to the existing outer replacement path.

#### Produced physical and model proof

Add private projected_main_textbox_publications_equal with the original and inserted CT_R references, the two actual publication strings, actual left and updated-right sources, destination_parent and the qualified current-frame candidate. It is called only after actual projected=true in this branch, never as a generic drawing equivalence helper.

First require original_xml exactly equals left_source.raw and inserted_xml exactly equals the updated right_source.raw for this narrow positive. Existing source_fragment and checked opening-growth mapping must reproduce their actual scoped forms without changing any bytes after the opening. Require the destination scope, their actual effective root scopes and source parent contexts agree without duplicate/default/unknown/normalization-sensitive namespace uncertainty. Preserve every lexical declaration and non-ID byte. Failure remains optional decline, not a new public refusal.

Using existing NsReader and XmlTree only over these two already produced bounded run strings, qualify one actual Word run, one typed Word drawing and one direct WP anchor. Positively correlate exactly one direct outer WP docPr with the original/inserted anchor's actual positive numeric id. Qualify exactly one nested inline image/docPr, its unchanged positive actual model id and positive prepared media row. Reject any further docPr, foreign or qualified id attribute, duplicate attribute, wrong host/range/QName, opaque competing host, default/ambiguous binding or unsupported typed content. Do not choose a docPr by position or localname alone.

The produced inner grammar is exactly the observed seven Word runs: ordinary text, inline drawing, Begin, instruction, separate, cached text and End. Bind the actual complete nonnested complex PAGE and plain physical cache through the existing immutable physical accessor, not rich-cache absence. Check the actual text/instruction/cache/flags, namespace-only carriers and distinct direct-run boundaries. This is an output qualification after the existing successful projector, not new input admission or general equivalent resplitting. Initial mixed seven/six is not declared equivalent independently of that real transition.

The qualified outer attribute-value range in each closed run must map back by checked offsets to that same actual publication. Require positive modeled outer ids and a differing lexical value. Compare EVERY byte before and after this ONE hole. The nested docPr id, complete projected Field/result/source envelope, geometry, whitespace, quote spelling, relationships, root attributes, opaque children and declarations are literal deciding bytes. No inner id hole, normalization, Debug string transformation or generic XML equivalence is allowed.

Only after physical, graph and current-owner proof succeeds clone the two existing post-projection run models for local comparison. On their single positively correlated OUTER typed anchor only set doc_pr_id to one comparison identity and clear its copied raw_xml. Keep nested inline ids/raw_xml, inner Field/source/cache/form, root carriers, all namespace facts, run properties and all other model fields untouched. Require full CT_R equality. The original's nested model is the actual input model, the inserted nested model is the actual existing projector result. No new CT_Document/Field/source_content_model parse is added, and no count-based or Debug-based pairing supplies correspondence. A failure of model equality declines, without silently pruning source facts.

#### Work, fallback and tests

New work includes candidate mapping rows and pointer/owner/selection checks, produced run closure strings, two strict XML trees and namespace/event/attribute ledgers, checked source offsets, exact publication comparisons, and two selected run-model clones with their real nested payload/COW costs. It is not zero-cost or per-paragraph total work. No additional document/model parse, whole-story clone, Source receipt, Field constructor credit, resource allowance or stronger F286/F294 bound is introduced. Existing mandatory input reads and all projector/error work remain before the new result. An unavailable candidate or optional proof retains the existing replacement and its actual first Result, including actual failures.

Retain source9's successful pre-matcher90case/two-public controls and its carrier/physical guard matrix unchanged. Add one focused existing-module post-projection control: a real normally read mixed7/6 pair, through actual main preparation/current frame, executes the existing project_paired_textboxes transition once and its existing two publications. Prove actual before/after physical shapes and source slots rather than synthesizing success or a projection flag. Require the new specialization returns the exact original publication, leaves original model/source and caller ids untouched by that optional proof, and retains literal nested id and all non-hole bytes. The public R3 formatting-ignored accepted mixed7/6 repeat is the deciding real regression, with full7cases/14destinations and zero repeat revisions in both modes.

Negative post-projection partners change outer layout, nested id, inner text/cache/instruction/flags, media bytes/MIME/missing/external/duplicate relationship, carrier/namespace, quote/opaque/root attribute or an additional docPr. They must decline the optional specialization and leave existing publisher/error behavior, with explicit actual input custody. Current/older/swapped/foreign/role7/shared/leaf/copied-without-origin and preprojected-source negatives remain labeled private when contradictory. Add actual whole single-origin handoff success through the real granular caller, and partial, scalar, repeated, generated, multiorigin, dropped-unit, wrong-borrow and full-clone-mismatch declines. No test provides a synthetic success token or calls the new specialization only with original direct run references to stand in for the deciding attributed path. Test direct-field/nontextbox/single-direct drawing fallthrough and exact source/equality preservation. No test fabricates successful projection or weakens held/Field/duplicate guards. The affected new specialization unit plus R3, R4 and F298 can share one fresh LIB and four catalogue/body pairs after independent contract closure and Root implementation grant. No new execution or production change is authorized by this proposal.

### Q1220 post-projection amendment adoption after Q1222 closure

Independent revised contract pass2 report0e3750bd reaches zero defects, smells and nitpicks for worker plan07eaa62a and exact raw sectiondcf36000, including its terminal newline. INT adopts that exact concrete post-projection contract and the actual rooted-borrow transport. This adoption supersedes the preserved proposal-only labels. Q1222's design blocker is closed, with implementation and actual acceptance still pending.

Implementation is authorized only within its explicit real granular singleton-origin handoff, current-root and complete-selection/clone proof, unchanged before-source versus actual projected source, successful existing projector/reconciled model, seven-run produced-output qualification, outer-only identity hole with literal nested ID, complete temporary run equality, exact original publication and old error/fallback/work boundaries. Keep every other caller None, the old single-direct policy and earlier six-run source proof unchanged. No generic resplit, model cache, Source permission or new model parse is approved.

Qualify one coherent successor with a fresh LIB and the exact new post-projection unit, existing90-case unit, full R3, R4 and F298 catalogues/bodies. This bounded eleven-command batch checks the changed current-frame mapping as well as the new path. Retain all earlier actual results and source/applicability limits. Independent changed-source microscope, meaningful mutants, scoped/strict and final gates remain due. No formal status change.

### Pass3 coherent remediation adoption

INT adopts correcting written full microscope pass3 Q1226/Q1227/Q1229 together. Validate complete actual parent contexts, preserve the actual scoped-query correction, and test the same substantive whole-origin decision used by the caller. No copied predicate, new Source authority or public behavior extension is granted. One coherent successor may run fresh LIB plus the affected new-unit and full R3 catalogue/body pairs, preserving prior old90/R4/F298 GREEN only with exact applicability. Independent changed-source microscope, meaningful mutations, strict/scoped and final gates remain due.

## Local preparation checkpoint, sprint-final acceptance pending

Status remains approved and F385 remains in-progress. The original claim Base is 7ce94f4b1a4d0be06ba8b3507240689c5b6d4a59, branch work/f-x385-codex. This supersedes earlier present-tense pending implementation descriptions, without relabeling any historical failure or unperformed observation.

The final comparison source is 6a205d338592bc14681ba70e64a4ac619fad47cad32e7067a2714dddd15129d3. Core source/analysis separation, host-only projection, same-call graph and source proofs, six-run early identity and rooted post-projection no-op are implemented under their adopted amendments. Both mandatory reads and Field/error/output authority remain unchanged. Original-model Source snapshots and property lookup never consume normalized analysis data. No Native document.rs, revision.rs, lower Field or public API change is part of this feature.

Genuine valid-PNG OLD regression is retained in F-X385-Q1198-valid-PNG-native1-20261128, independently assessed by F-X385-valid-PNG-native1-runtime-pass-1.md. The final restored GOOD campaign F-X385-mutants-native1-results-20261128, manifest980a6ac2332b83294ee0a843750e9e339181e7b374567f2973c0096303e426c7, has a fresh LIB, seven exact catalogues and seven passing bodies R1/R4/R5/R7/R3/R6/new post-projection unit. It preserves real per-case premises, actual public Results, both literal destination graphs and repeat assertions. Prior named F298/F390 controls remain applicable by exact unchanged-source proofs, rather than an all-tests-fresh claim.

Independent full microscope passes1 through4 cumulatively assess the complete implementation. Pass4 is clean with zero defects, smells and nitpicks. Its a65 source extends to final6a through the clean lint-only applicability report872a4921. Adopted Q1234 to Q1237 are six mechanical test-lint corrections with exact production and predicate preservation. Q1238 corrects only scoped-controller input metadata. Scoped-static3 manifest081d8731b45edcd4d98dd081b100d2289b8103c45a5769b9b20ee5b147139faf records actual fmt, strict all-target/all-feature rdocx and strict rdocx-py lint success. No source change follows that qualification.

Independent F-X385-mutants-runtime-pass-1.md qualifies eleven original campaign faults. Original M07 survives and M07R returns None, both preserved. Q1240 closes only through the distinct M07S output fault: actual six-command runtime manifest27290080afa5ebebf8eac878a694f55a0c2d52fc9f0fc6eea6a11a499125c170 captures returned Some XML with qualified anchor and inline docPr IDs0/0 versus original41/42, followed by exact GOOD restoration and passing unchanged control. Independent F-X385-M07S-runtime-pass-1.md, SHAfd0604cdeadd4797d5f5197b4321a4d0837e218e6200d74e796fbef716c717ba, qualifies that intended fault with zero defects, smells and nitpicks. Twelve meaningful sensitivities are therefore available without relabeling either failed validation epoch or the separate derived-ID publication fault.

The installed Python consumer has independent source assessment, but no actual fixed installed-extension test is claimed. Preserve its imported-artifact and literal Field/media/destination oracle obligation at integrated installed qualification. Full workspace/installed suites, typing/CLI/WASM, immutable49 hash entries and seven samples, SDK Office2019/2021 schema controls, Word16.115, quiet-window F286/F294 Native/Python/RSS/timing, three-host SemVer and the single authorized hosted CI gate remain pending. No extra constructor/allocation measurement, resource allowance or Source credit is inferred. Prepare/integration is not completion, and no final delivery ledger or completed status is recorded.

## Q-S961-INT-3926, Retry the Issue 158 fixture download after HTTP 504

The saved main CI Python binding job on `eb980e94` reported HTTP 504 for both Issue 158 Word tests before they reached their document assertions. The retained `MAIN_CI_FAILED.log` records the two failures at lines 1741 and 1742. The original helper in `crates/rdocx-py/tests/test_python_docx_parity.py` attempted the public attachment once when `RDOCX_ISSUE158_REPORT` was unset. The confirmed failure concerns fixture transport. The current integrated source previously passed the retained installed checks with the local fixture override.

Keep the original fixture URL, 30-second request timeout, expected SHA-256, override handling and both Word test bodies. The fallback retries HTTP 504 twice at most, closing each failed response before waits of one and two seconds. It propagates the original final HTTP error and other unhandled failures. The existing checksum gates publication to the same fixture filename.

The independent source review digest is `9ba84e3e0aec9941150c2512f9e0e2a560248608d1a271442ca8ab0aeacc08e9`. The independently reviewed isolated mock trace `c9a9793aacc6d53c2ab38538ec0cf1163e5c470124a97ae3d95a0782161b4028` shows one request and no output on the predecessor, exact fixture bytes after two 504 responses on the successor, and unchanged first-response and local-override success. The trace review digest is `1ac554ee0778af0e753b4c3015501ae035de6376cc6cc9aa23b77545a7a4f0e2`. The local trace used no live HTTP requests or product operations. Exact hosted CI evidence remains pending at the existing final gate.

The affected test contract is fixture availability. The existing original assertions, retained corpus checksum and final gates continue to apply. HLD 14 records this finding under F-X385. No new HLD product requirement or hash change is earned by the transport repair.
