# F-X294, Repair default and sparse comparison throughput regression

**Status**: completed
**Sprint**: S96.1
**Size**: L
**Depends on**: F-X284, F-X291

## Problem

Issue446 comment6739409618 reports a comparison slowdown independently of word-fragment output growth. Both400changed of400paragraphs and100changed of1000paragraphs regress in run and word modes. The reported run output XML remains152KiB and148KiB across the two versions. F-X291's word emission repair therefore cannot establish that default-run preparation is repaired. The current full public Python boundary includes cloning, before/after serialization, native comparison, diagnostic conversion and conservative owner publication at `crates/rdocx-py/src/document.rs:14939-15000`.

The native pipeline separately prepares both inputs at `crates/rdocx/src/comparison.rs:1137-1138`, builds physical source/owner inventories, emits revisions, and proves accepted/rejected destinations at1600-1755. `comparison_input` at3441 stages the package and parses the actual main source. `normalized_package` at6967 reads the current physical source and every relevant story. These were source-read cost candidates at initial approval, without measured bottleneck attribution. The actual local repair checkpoint below records subsequent work. No qualifying ordinary timing campaign has executed.

## Spec reference

- `docs/hld/14-development-backlog.md`, F-X294, its original four-row scope and regression gate.
- `docs/hld/03-architecture.md`, comparison physical ownership, attributed source and accepted/rejected destination proof.
- `docs/hld/04-opc-and-packaging.md`, “Checked Word operation source ownership”, exact resource/error and source-preservation rules.
- `docs/hld/10-bindings-spec.md`, “Python Word document operations” and comparison granularity, mutation and held-owner policy.
- `docs/hld/12-testing-strategy.md`, “Word document-operation parity controls” and identified build/profile, ordinary artifact, raw sample and bounded-work requirements.
- `.claude/plans/F-X272-design.md` and `.claude/plans/F-X279b-design.md`, existing field/revision preservation, split-run equivalence and postcondition contracts. Their completed historical status is unchanged.

## Approach

The initial approved package was finite count/function diagnosis. Its actual
observations and the operative R1/R2 repair amendment below now define this
contract. F-X284 and F-X291 completed their genuine local integrated provider
checkpoints before the existing F-X294 claim. Their named final acceptance debt
remains. The14 new draft barrier and exclusive source lease still gate a new
repair implementation wave. Contract review supplies no execution proof.

Authenticate ordinary0.16.4, released M0.17.0 and the F-X291-integrated pre-repair ordinary artifact. Freeze each version's actual factory/config/input bytes and changed indices outside the public clock, recording actual producer differences rather than silently substituting another input. The user's2026-11-10 ordering keeps current focused diagnosis count-only and functional while other projects may compile. Preserve the frozen pre-repair artifact for the original0.16.4/M and M/pre-repair pairs, and collect those pairs plus the required M/final-repaired pairs in the consolidated campaign after performance source changes are integrated. Every original four-row, three-fresh-alternating-pair protocol and min/median/max remains unchanged. The original outcomes remain800or200new records, default/explicit Run agreement, unchanged/old-revision owner preservation and exact accepted/rejected destinations. Old reported timings are not current observations or absolute budgets.

If causal separation requires private instrumentation, its initial scope is only the existing PyDocument.compare clone, before-to_bytes, native compare, after-to_bytes, diagnostic tuple and prepare/commit/install stages, plus Native comparison_input(self/edited), tracked emission, resolved_package(accept/reject) and normalized_package(edited/original). Current diagnosis records actual side/operation/traversal counts and already-produced input/output bytes, without elapsed clocks or RSS claims. Do not add semantic getters, replace a Source read or infer a traversal bound from a constant entry count. Use a separate source-pinned diagnostic artifact, actual successful build and complete effective profile, with actual source/control review before execution. Observer/configuration costs stay disclosed. Counts do not replace final ordinary-artifact timings.

The operative R1/R2 amendment below selects the precise engineering repair
supported by the count cohort and independent contract review. Its fixed
callables, immutable source boundaries, fallback, local sensitivity and HLD list
apply before any repair implementation. The14-draft barrier and exclusive
source lease remain. Other unselected caches or general comparison rewrites
are outside this contract. Current source preparation, postconditions,
Source/Field/resource/error and conservative publication remain unchanged.

Final A294causal reduction and interpreted ordinary results remain unmet until actually established. If a cost is required rather than redundant, record that fact and keep unmet issue criteria open rather than silently changing acceptance. A remaining unexplained regression keeps F-X294andIssue446open. Diagnosis-only work cannot complete the repair story.

The full unchanged Native/Python signature definitions are the single contract in `.claude/plans/F-X291-design.md`, Behavior contracts and evidence. No new exposed operation is introduced here. Preserve those signatures. Native Document::compare delegates to compare_with_options with defaults. Python compare keeps its current arguments/defaultRun, diagnostic tuple and RdocxError channel. CLI options/counts/atomic output are unchanged. No public API, product file/module/trait/feature is introduced by the initial contract.

## Consumer map

| Rule | Actual entry and output | Owner/caller policy | Lifecycle compared |
|---|---|---|---|
| Input preparation | compare_with_options and comparison_input | Actual package/model/source preparation for both inputs, original first error | New/opened source, changed/refused/no-op, independent input ownership |
| Tracked output and proof | compare_body, normalized_package, resolved_package | Current IDs, field roles, accepted/rejected destinations and preserved old revisions | Emission, selected resolution, save/reopen |
| Full measured Python call | PyDocument::compare | Before/after bytes, native call, tuple, owner preparation and commit all inside original public clock | Current/held/fresh handles, no-op and failure publication |
| Native/CLI controls | Document::compare and CLI commands::compare | Same semantic result, CLI counts only new records and publishes after success | Same input, actual serialized output and process result |

## Behavior contracts and evidence

The authenticated body and comment are at `.claude/scratch/S96.1-github-intake-20261109-2/CURRENT_PUBLIC_RECORDS.json`. The comment is [6739409618](https://github.com/tensorbee/rdocx/issues/446#issuecomment-6739409618). Its reported source is released0.17.0 at `eb980e94c8ae1f8b42612f918482bc627e0141a0` versus0.16.4 macOS arm64 wheels. Those reported times are history, not current observations.

| Original row | Reported0.16.4 /0.17.0 | Exact required scope |
|---|---|---|
|400/400 changed, run |0.21s /0.92s | Default/explicit-run agreement, ordinary full public call,800new records on this one-change-per-paragraph input |
|400/400 changed, word |1.32s /13.94s | Same fixture with word granularity, no scalar-output regression,800new records |
|100/1000 changed, run |0.30s /1.10s | Every tenth paragraph changed,900unchanged owners preserved,200new records |
|100/1000 changed, word |0.77s /4.30s | Same sparse fixture with word granularity,200new records |

Before any new timing, freeze the exact generated original/edited bytes and script configuration for each version, build/interpreter/import/native identity, actual options and changed paragraph indices. Preserve the report's setup of freshly constructed inputs and a fresh byte-opened original outside the timed compare. Input construction, output inspection and external hashing stay outside the clock. Actual serialization performed by compare itself stays inside. No hidden warmup, skip or favorable retry is allowed.

For each row, use three fresh alternating pairs for ordinary0.16.4against released M0.17.0 and separately three fresh alternating pairs for M against the current F-X291-integrated ordinary artifact. Record pair order0.16.4/M, M/0.16.4,0.16.4/M and separately M/current,current/M,M/current, with every raw sample, min/median/max and clock/host state retained. After any later approved production repair, repeat the required final M/repaired-current pairs on that genuinely changed source, preserving earlier diagnosis. A fresh process has a fresh prepared input, not a warmed model from a preceding sample. Separate successful baseline/preparation from a benchmark failure. Report XML bytes, run/text-leaf/revision counts and accepted/rejected destinations outside the window. The old0.16.4 timing is a reference for causal analysis, not permission to drop later required behavior. No universal0.21s or new absolute ceiling is inferred.

Performance acceptance must include an actual identified causal work reduction with a real sensitivity control and an interpreted ordinary-artifact result, not merely a changed histogram. A remaining unexplained default/sparse regression is unresolved. F-X285's original79flat/5linear/Issue407/Issue437/Issue445 and full Markdown protocols stay independent and unchanged.

## Dependency readiness

F-X284 and F-X291 completed their actual source-integrated genuine local checkpoints before this claim. Their final integrated rider debt remains pending. Checkpoint completion, not review labels or design approval alone, supplies dependency readiness. F-X291 retains its exact Native/installed Python/CLI functional source/shape proof, zero-finding independent microscope, scoped evidence and integrated ancestor, with named final rider debt.

All eleven plans must describe and approve their bounded initial work before implementation. F-X284 then executes its authenticated released-source review and genuine local provider gate. F-X285 and F-X286 may claim only after that actual checkpoint. F-X294 may claim only after actual F-X284 and F-X291 checkpoints. Design approval does not complete a provider or authorize an unspecified production optimization. Qualification or diagnosis-only initial work is an explicit executable contract. A production repair not specified by that contract requires a precise plan revision, contract closure, independent review and approval before that repair starts. Its implementation waits for the same real dependencies and exclusive source lease. Final numerical, memory and native obligations remain unchanged. Failed results stay failed and cannot complete a repair story through preparation alone.

Shared comparison.rs, binding document.rs, existing test carriers and HLD sections require exclusive writer ownership. No source implementation begins under an unselected causal hypothesis.

## Acceptance criteria

| ID | Setup | Expected outcome | Local evidence | Final qualification |
|---|---|---|---|---|
| A294-1 | All four original comment rows | Every row retained with exact defaults/options/input history, shape and current artifact identity | Source/fixture/recorder authentication | Complete ordinary baseline/current raw outcomes |
| A294-2 | Default versus explicit run | Same semantic output, new revision counts, diagnostics and publication | Native/Python/CLI existing carriers | Installed public consumer union |
| A294-3 | Selected bounded producer repair | Real redundant traversal/allocation eliminated without skipped mandatory proof | Count actual successful and rejected visits, old-source sensitivity control and repaired GREEN | Ordinary timings and independent microscope, no diagnostic-only speed claim |
| A294-4 | Dense and sparse targets | Accept reaches edited and reject reaches original, unchanged owners and prior authors preserved | Exact text/format/field/source and selected revision controls | Saved/reopened destinations and applicable SDK/Word union |
| A294-5 | Malformed/private/late failing owner | Original first error, Source/resource verdict and immediate-input atomicity | Refusal beside valid control, held/fresh/native observations | Installed runtime and final affected risk union |
| A294-6 | Final interpretation | Four-row slowdown explained and repaired where redundant, no unexplained residual declared complete | Raw timing/count/semantic join | Issue446 closure requires this story plus F-X291/F-X292/F-X293 |

## Test matrix

| Case | Combined state | Observable discriminator | Wrong implementation rejected |
|---|---|---|---|
|400changed versus100sparse | Run and word, current defaults | Exact800/200records, unchanged owner positions and phase work | Word emission alone called a shared preparation fix |
| Omitted versus explicit run | Same independently opened source | Same diagnostics/destinations/shape | Benchmark secretly selecting a cheaper mode |
| Same text split differently | Mixed formatting and protected token | Existing zero-revision and one-word contracts retained | Whole-owner/raw-shell shortcut drops or changes attribution |
| Late invalid namespace/field | Valid prefix then actual failing owner | Original first-cause failure and unchanged state | Prefix cache or successful early return skips a later reader |
| Previously revised owner | Unchanged old revisions beside new edits | Existing author XML and IDs preserved | Faster global accept/reject erases previous review |

## Rejected alternatives

- Treat F-X291 coalescing as a fix for the distinct unchanged-size default-run regression.
- Bypass input preparation or destination postconditions to imitate older unsafe behavior.
- Introduce a persistent cross-document proof/model cache or broaden Source credit.
- Replace the public Python measurement with a native microbenchmark or warmed source.
- Declare success from reported timing tables, changed output size alone or favorable retries.

## Test plan

**Test gate, verbatim**: regression.

| Timing | Category/carrier | Required proof |
|---|---|---|
| Initial diagnosis | Actual F-X284/F-X291 checkpoints, identified ordinary subjects and four-row recorder | Exact fixed fixtures/options/public clock, actual outcome capture and current source/profile identity. No production repair authorized |
| Later approved production revision | Existing comparison.rs tests and rdocx integration/regression carrier | Exact named old-source RED/fixed GREEN at the revised invariant, valid and refusal states before source repair |
| Local scoped | Existing rdocx-py test_core.py and CLI integration.rs | Public default/run/word behavior, held-state/error/count/output agreement |
| Final integrated | Ordinary identified wheels and diagnostic-free Native/CLI companion | All four original rows, complete raw samples and exact semantic output |
| Final integrated | One full/risk/native/hash/typing/package union | All affected independent obligations preserved, no per-worker complete suites or oracle repetition |

At initial contract approval no timing, product import, build, test, native
action or implementation had executed. Subsequent actual private producers and
untimed observations are attributed in the checkpoint and operative amendment.
The earlier private diagnosis does not verify R1/R2. Subsequent actual local
source-bound sensitivity and fourteen regressions are recorded below. The actual full
independent implementation microscope is now clean, with actual local public consumer
evidence recorded below and ordinary qualification still explicitly pending. Any future transport or
instrumentation revision still requires affected source/admission review.
Missing observations are execution work, not a user budget question.

## HLD impact

- `docs/hld/03-architecture.md`, ephemeral same-source range reuse and exact deterministic alignment with full fallback.
- `docs/hld/12-testing-strategy.md`, full-output tie/fallback/work sensitivity and the unchanged ordinary timing protocols.

This is the definitive list for the operative finite R1/R2 amendment below.
Earlier diagnosis changed no product intent. Packaging and binding contracts
remain unchanged inputs. Their actual expansion requires a revised design.

## Risk routing

Initial diagnosis triggers performance/build/artifact/semantic applicability and changed private recorder admission controls. Pin original four-row workloads, full public clocks, ordinary producer/import/profile identity and actual destinations. Private phase instrumentation must preserve actual source reads and independently disclose its source/configuration/observer cost, with actual source/control review before execution.

The finite R1/R2 amendment below adds same-source reader reuse and exact
alignment routing. It changes no public PyO3/API, publication or resource
policy. Its actual source/parser/Field/shared-consumer and performance risks
must satisfy the named local controls and original final Native/binding/CLI/
typing/package/WASM/hash/pixel union. No source lease follows from design
adoption, and existing final independent gates remain due once.

## Hash harness

Expected unchanged beyond any separately reviewed F-X291 output change. A timing optimization grants no new behavioral baseline delta. Investigate every unexpected key, and retain deterministic font mode for the final hash/pixel union.

## Implementation checklist

- [x] Approve all eleven bounded initial contracts, preserving actual dependencies and exclusive source ownership.
- [x] Complete actual F-X284 and F-X291 provider checkpoints before claim.
- [x] Authenticate full issue body/comment, all four workload rows and actual0.16.4/M/current ordinary prefix producer subjects. The prefix current subject is not the final repaired artifact.
- [x] Validate the fixed fixture/options/public-clock specification, transport negative controls and actual untimed diagnostic cohort with retained failures.
- [ ] Capture all original48 pre-repair and24 M/final ordinary timing observations under the approved consolidated protocol, with no favorable retry.
- [x] Review private count instrumentation and actual source/profile/build evidence before interpreting the untimed counts.
- [x] Revise, independently review and approve exact R1/R2 mechanisms, genuine old-source RED/fixed-source GREEN, different sensitivity controls and definitive HLD03/12 intent.
- [x] Implement R1/R2 and record fourteen actual unique Native LOCAL passes, exact test-only source applicability, affected strict lint and reviewed HLD03/12.
- [x] Complete the actual full independent implementation microscope on the final three-file source, with zero defects and zero smells.
- [x] Execute the six selected local installed Python/CLI cases for default/run/word, held-state/error/count/output evidence. Actual public continuation2 passed all six with exact membership and final guards, reusing successful CLI/wheel production and retaining the UV setup failure.
- [x] Adopt accurate feature-local metadata, pass affected cheap checks and validate the actual scoped final-acceptance handoff against source Head `ad571980ff93ae9f90b5bb96c9cd5008d9a91c0b`.
- [ ] Qualify final ordinary repaired source and all affected final union obligations. Diagnosis and local work bounds alone cannot complete this story or close Issue446.

## Open questions

Q-S961-01 and Q-S961-02 are answered by the user. On2026-11-10 the user selected focused diagnostics first, could not guarantee a compiler-free host while other projects build, and requested one consolidated timing campaign after performance changes. This adopts count-only current diagnosis and defers all original qualifying elapsed observations without omitting them. The initial diagnosis selected no repair. The operative independently reviewed R1/R2 amendment below now supplies the finite source contract, with implementation still gated by the14-draft barrier and source lease. No native/numerical gate is waived.

## Timing-order and execution checkpoint, 2026-11-10

Actual F-X284/F-X291 local provider completion precedes this claim. Ordinary0.16.4 and M have authenticated hosted producer/source/wheel linkage, with unavailable numeric hosted build exits retained as null. The initial current subject is the actual5c764352 source prefix and ordinary optimized wheel `adab70a02940c5287582594678b5c642ddc6e27ff02f16f364da7e8c1a7f8eff`, native `4980707d0242e35319d134271e99aeb4c60e0c1fd5335c6bee74e498ad8a5970`. It is not the later F-X290-integrated or final repaired artifact. Its actual build/source proof, fresh target installation, three controlled routes, nine recorder controls, eight new untimed factories and four authenticated historical M factories remain separate applicable observations. Three focused monitor controls also passed. Their synthetic windows are not real host admission or comparison timings. No deciding timing call has run.

The user-approved ordering changes when elapsed protocols run, not their consumers, samples, input history, source authority or interpretation. Keep all48 original pre-repair diagnostic calls and the required24 M/final-repaired calls available as separate cohorts in the final consolidated campaign if a production repair is implemented. Each cohort keeps its original three alternating pairs per row, fresh processes, original public clock and full postconditions. Current work counts and functional sensitivity controls may establish a causal candidate before those elapsed observations. A later exact repair still needs a closed reviewed contract before source edits, and F-X294 cannot complete without final interpreted ordinary outcomes.

## Initial diagnosis package and retained boundaries

The initial diagnosis was the sole approved work scope before the operative R1/R2 amendment below. Its actual source/artifact/evidence identities remain historical rather than candidate builds. Actual F-X284/F-X291 checkpoints preceded claim. Every original A294acceptance obligation remains due. Diagnosis is not regression repair, feature completion or Issue446closure.

## Initial contract approval, 2026-11-09

Codex completed the canonical semantic contract closure and approved the finite initial scope specified above. Both user scope decisions are preserved. Existing callable consumers, imported states, payload/owner/lifetime boundaries, acceptance criteria, local/final evidence, actual dependency status, risk routing and definitive initial HLD impact were reconciled against released M. Historical preparation wording describes its earlier stage and does not override this approval. Approval supplies no execution, actual provider completion or final acceptance. Any production repair outside the precise approved scope requires a revised closed and reviewed contract before product edits. The actual opening F-X284 checkpoint still precedes product implementation.


## Operative measured repair amendment, 2026-11-10

This amendment superseded the earlier diagnosis-only restriction for the exact
R1/R2 mechanisms below. Codex adopted the independently reviewed engineering
contract under the existing repair authorization. At adoption, the separate14
design barrier still prevented a new implementation wave. The later approval
checkpoint resolved that historical barrier before the claimed implementation.
This amendment did not complete F-X294. Original A294-1 through A294-6 and all
final obligations remain unchanged.

Actual untimed cohort2 completed16 public target calls and eight collectors,
all24 children exit0, eight reference/private observable joins equal and20
final guards true. Its source-prefix5c764352 and diagnostic wheel remain their
actual historical subjects. Earlier launch/install/import-setup failures stay
retained. No elapsed, allocation-share, RSS or CPU attribution was measured.
The retained evidence is
`.claude/scratch/S96.1-design-inputs/f-x294/count-cohort-2`.
The precise source-only contract and mathematical proof are preserved in
`f-x294/measured-repair-contract-1` under that same design-input directory.
Its REPORT digest is
`ec9ef27334d2736be1febe4e035792b1e8338576b93e7d318e30cdb23af48618`.
Actual independent review is
`.claude/reviews/F-X294-measured-repair-contract-pass-1.md`, with0defects
and0smells. That is contract review, not implementation or timing proof.

### R1, reuse the successful immutable body range

In existing `crates/rdocx/src/comparison.rs`, `normalized_package` retains its
main-part lookup, first UTF8 validation, optional text-box masking and physical
coordinate projection, then its actual `main_body_source` call. Borrow
`&source[body_range.clone()]` from that exact returned range and immutable
source. Replace only the two subsequent `extract_body_inner` operands passed
to `story_document` and `guard_source_body_at` with that slice. Keep both real
consumers, every guard argument, bindings, base offset, coordinates and order.
Other `extract_body_inner` uses stay unchanged. No retained range cache,
Source/model substitution, Field identity skip or resource credit is permitted.
The first real scan remains the authority for namespace/depth/range errors.
Actual typed parsing and later source/metadata validation still execute.
Existing offset/BOM behavior is outside this repair.

### R2, exact delete-first alignment

Change only the matching computation inside existing `align`, after its
callers have prepared the real String signatures. Retain the current positional
gap emitter and every paired/deleted/inserted index, order and multiplicity.
Remove the forced common prefix from the DP problem with exact restored
indexes. Do not trim a common suffix. The counterexample original[a,b] versus
edited[b,b] must preserve[(0,None),(1,0),(None,1)].

A substantive private helper returns `Option<Vec<(usize, usize)>>` of matches.
The fast domain requires exact String uniqueness in BOTH COMPLETE input slices,
including the prefix. Build two invocation-local borrowed sorted views with
original indexes and deterministic String/index ordering. Adjacent duplicates
return None. Visit edited keys in their actual order, binary-search the original
view, and retain exact common pairs. No owned String clone, hash-only equality,
model equality, pointer proof, public abstraction or dependency is introduced.

Compute each pair's exact suffix increasing-chain length by reverse edited
traversal and a reversed-original-rank Fenwick prefix-max tree. Greedily select
the earliest edited pair whose original index is still admissible and whose
suffix length equals the remaining optimum. This reproduces the old
original-delete-first tie rule, not an arbitrary optimal chain. Keep all local,
prefix and caller offsets explicit. Shell, word-group, typed projection,
physical note/run/row/control and Field boundaries stay with their existing
callers. `pair_gaps_by_kind` retains its separate quadratic matrix.

Every optional metadata collection uses checked dimensions and fallible
reservation before population. Some(empty) means a qualified no-common-key
result. None means duplicates or metadata/dimension decline. Drop fast metadata
and use the exact old DP recurrence/backtracking on the full input or proven
prefix residual with restored indexes. No public error, cap, threshold,
retained cache or changed allocation guarantee is added. Update/query rank
arithmetic must not wrap. Disclose actual capacities, stack and peak overlap.
A declined fast attempt performs both preparation and fallback work.

### Local and final proof for this amendment

Use the existing comparison test module and existing Native/Python/CLI carriers,
without a new test binary. Compare COMPLETE paired output to retained old DP for
empty, one-sided, identical, duplicate, prefix-duplicate, disjoint, reversed and
interleaved unique inputs with multiple optima. Include the suffix counterexample,
rank endpoints, restored offsets and real internal metadata-decline control.
Actual source-bound output equivalence is required for all affected callers.

For R1, compare ordinary/alternate namespace scopes, masked text boxes, opaque
siblings and malformed source, including first cause, raw parts and actual
physical coordinates. Public successful comparison must retain diagnostics,
IDs, unchanged owners, saved/reopened accept/reject destinations and held/fresh
state. A valid prefix followed by a real held-owner refusal must remain atomic.
Freeze exact old-source work predicates before execution. A missing new helper,
failed setup or mathematical complexity statement is not genuine work RED.

Root's finite symbolic experiment matched106276 unique pairs and16129 duplicate
prefix pairs. It used quadratic suffix-chain computation, not Fenwick/Rust.
It supplies bounded design corroboration only. Actual source-bound RED/GREEN
and work sensitivity now have the local observations recorded below. The actual
full independent implementation microscope is clean. Local public runtime
evidence is now actual. Affected metadata checks and structured handoff validation passed. Integration remains pending.
No provider checkpoint or dependency completion is created by this amendment.

Retain V1 source/artifacts/collector and its actual matrix-loop invariant
`dpCells = left * right`. Any future V2 requires separately reviewed source,
artifact and collector provenance, actual algorithm/branch, prefix/residual
metadata and actual DP/sort/lookup/pair/greedy/Fenwick/emission visits. Include
failed attempts and checked counter overflow as unusable, not favorable
saturation. Original dimensions never substitute for measured work.

All48 original pre-repair calls and24 final M/repaired comparisons remain in
the consolidated ordinary-artifact campaign with the original four rows,
three alternating fresh pairs, full public clock and all postconditions.
No diagnostic wheel becomes an ordinary timing artifact. An unexplained
residual keeps this story and Issue446 open.

### Definitive HLD impact and risk routing for R1/R2

- `docs/hld/03-architecture.md`, ephemeral same-source range reuse and exact
  deterministic alignment with full fallback.
- `docs/hld/12-testing-strategy.md`, full-output tie/fallback/work sensitivity
  and interpretation of the unchanged ordinary timing protocols.

These replace the initial diagnosis-only None list for this finite repair.
Packaging and binding specifications remain unchanged contract inputs. An
actual change to their contracts requires a revised design before editing.
Route actual source/parser/namespace/Field/error/resource/shared-consumer and
performance changes through their applicable local discriminators and final
Native/binding/CLI/typing/package/WASM/hash/pixel union. Preserve deterministic
fonts and every independent native rider. Expected harness delta is unchanged.
No new module, trait, generic, feature, public API or numerical budget is selected.


## Local implementation checkpoint, 2026-11-11

This checkpoint records actual retained evidence. It does not declare a completed
feature, final scope pass, provider completion or issue closure. Status remains
approved and delivery remains in progress until the actual integration workflow.

The immutable claim Base is `5c76435246e1f24318360ef0e72afb05db1489e7`.
The worker HEAD before this local checkpoint was `cfc3b52407ddc9287157cf2e026ec79313e49521`.
The final local comparison source digest is
`35a833e8adef7a6a63093daa2404401ff33d1f0b68155c9a12150d35437cfdac`.
At the preparation checkpoint, the implementation and HLD03/12 were
uncommitted. The structured handoff records the actual subsequent source Head.

Actual local evidence consists of three genuine old-source semantic-before-work
REDs and fourteen distinct current Native LOCAL passes. The first eight current
passes retain their Source2 artifact and source identity. Six remaining passes
use the Source4 artifact after two reviewed fixture-only changes in the same
cfgtest function. Production and the other thirteen control bodies are exact.
The original failed CHECK, fixture and destination attempts remain failures.
Affected all-target/all-feature strict Native lint passed. Root separately
recorded format check0, prose0 and diff0, and independently reviewed HLD03/12.

The private completion preparation packet indexes the actual raw outcomes,
source maps, retained executables and bounded source/HLD reviews. It now also
contains the separate actual full independent implementation microscope at
`.claude/reviews/F-X294-implementation-pass-1.md`, with zero defects and zero
smells. Earlier source preflights retain their original limited scope.

The three Python and three CLI cases have actual successful ordinary DEV
local outcomes in `/private/tmp/s961-f294-public-continuation-2/public-2`.
The first attempt produced the CLI/list and wheel successfully, then UV venv
setup failed under the sandbox. The continuation preserved that failure and
reused the authenticated successful artifacts without rebuilding. All eight
remaining children passed, including exact Python3 JUnit and CLI3 membership,
full installed identity and all final source/tool/config/artifact guards.
The actual whole implementation microscope remains separately clean. The raw
continuation COMPLETE's inherited sentence listing that review as pending is
conservative historical wording, not the current review disposition.
No local ordinary wheel qualifies final optimized timing or final acceptance.

All original48 pre-repair calls and24 final M/repaired calls remain unperformed.
The public clock, four rows, three alternating fresh pairs, full postconditions,
ordinary profile and exact input histories remain unchanged. The final Native,
Office/SDK/schema/opaque/source/Field/refusal/held/ownership, F286 calibration/
history/RSS, installed public, whole typing/stubs, packaging, WASM, hash/pixel,
documentation and integrated workspace risk union remain pending. Expected
harness output stays unchanged except separately reviewed F-X291 behavior.
No timing, allocation-share, RSS, CPU, full-suite or native parity gain is claimed.

## Q-S961-INT-3947, Reuse the qualified late bookmark body scope

The affected independent design review is `77b8896c83fda7bf237e3c96ddd71a5acdcba1efdc42c0fabe32f6f942d66f14`. Adopt the reviewed source contract in `crates/rdocx/src/comparison.rs`. Bind the exact unchanged d472 Git comparison blob, then use the independently reviewed Q3836 paired-body proposal and its retained ordinary afterimage as the causal beforeimage. The separately instrumented SOURCE3 afterimage supplies diagnostic evidence. Other active changes in the working copy are outside this binding.

### Selected mechanism

Reuse the effective body namespace bindings already returned by the successful ordinary paired body reads when the same call later asks for the bookmark projection. Qualify only the ordinary two-sided main story branch. Move or borrow the existing per-side scope values locally until the late decision. Every other caller or branch retains the existing full late body read. Keep the repair within the one comparison owner with no persistent cache, new parser, extra traversal, buffer comparison, hash pass or additional allocation for reuse.

Prove the exact original and edited Document receivers, main part selectors and immutable byte borrows from package.get_part after input preparation, possible crossing-reply substitution, story reconciliation and relationship remapping. Bind each fact to the complete successful main_body_source invocation for those exact bytes. Original facts serve only original receivers and edited facts serve only edited receivers. Carry lexical source provenance through the unchanged interval. Candidate clone, body replacement, related story updates, drawing and footnote publication and staged reopen act on a distinct candidate. Contract review and microscope must trace direct assignments, part substitution, borrowed and cloned owners, pending Source and relationship mutation, and every role-dependent branch in that interval. A part name, generation, pointer match, model equality, range alone or hash equality does not qualify reuse. Missing provenance, possible mutation, different source role or a different parser interpretation declines to the original late body read.

Preserve the late package lookup, UTF-8 validation and root namespace read in the same order for each side. Preserve original-before-edited ordering and the early true return on the first root/body mismatch before touching the other side. Use the original body binding sequence and existing BTreeMap collection semantics, including duplicate-key handling. Preserve default absence, empty default, explicit Word and foreign defaults, named aliases, local overrides and literal bookmark bytes. Preserve the one-non-Word-default rule, exact projection result and existing error values. The earlier paired reader still performs the original successful main_body_source parser checks on both inputs at its original point. That reader returns at the selected body close and supplies no validation credit beyond it. The late duplicate scan is eligible only when its prior fact proves the same successful body parse through that close on the same immutable operand, with the original late root check still able to fail first. Keep full fallback for extraction-only crossing-reply and Main-ignored paths, TextBox-ignored dispatch in this revision, absent or unproven facts and all existing direct helper controls.

References in the pinned paired afterimage are comparison.rs:2657, :2753, :2813, :2984 and :10381 under Q3836-F294-PAIRED-BODY-READ-SOURCE1. The independent dense observations show no difference across all 14 matched Publication counts. The current late readers recorded 5,616 event attempts and 101,062 cursor bytes. This defines a work hypothesis for those two reader sites. The previous +7.96% dense Run result remains unattributed.

### Shared consumers

Native Document::compare and compare_with_options, the PyO3 Document.compare route and the CLI compare command share the edited native owner. Explicit Run, default Run and Word still take the existing ordinary routes. Preserve the exact exposed API and diagnostics, both existing wrapper serializations, atomic conservative replacement prepare, commit and install, all Source, Field, comment, footnote and revision guards, unchanged and preexisting revision owners, held and fresh handles, and saved and reopened output. See crates/rdocx/src/comparison.rs:2470, crates/rdocx-py/src/document.rs:15256 and crates/rdocx-cli/src/commands.rs:1995.

### Evidence and verification

Test gate is regression. The smallest deciding local control uses the exact retained dense ordinary source pair and original public Run expression on the pinned paired beforeimage and future corrected candidate. The real old path must complete and witness the two earlier paired body readers and both real late body readers, including events, cursor bytes and ranges, before failing only the stronger work expectation. The candidate retains the earlier readers and both original late root reads and omits only the two qualified late body readers. Use an existing scoped work carrier. A missing helper, failed setup, absent work witness, unrelated decline or vacuous comparison supplies no RED.

Use the existing comparison tests and regression carriers for both non-Word-default side orders, empty and explicit Word defaults, independently named and body-local declarations, early original mismatch, declined or unpaired facts, and malformed or missing source on either side. Establish identical first error for actual failing calls, including a valid first side followed by a genuine later refusal. Verify unchanged immediate input and held owner state. On qualified success preserve physical pending, accepted and rejected package facts and reopened destinations, ordered public diagnostics and revisions, unchanged owners and prior authors. Use existing public Native, installed Python and CLI controls for same input, default and explicit Run, Word and the affected namespace/refusal case. An additional sparse M Publication run cannot establish the dense mechanism. The original four-row ordinary release-artifact qualification and A294-6 remain independently due.

### Direct late-helper discriminator

Run the original and proposed late bookmark helpers directly in the existing comparison test module. Build the private test Documents by putting the actual source bytes or actual missing part into the existing package owner before the helper call. Keep these controls separate from the public malformed cases, which can be rejected by comparison_input or the earlier paired reader and supply evidence for those earlier guards. A direct control qualifies only if the original and changed helper both reach the intended original late access or parser boundary.

Use scope-local test traces at the executed side-specific package lookup, UTF-8 gate, root parser and body fallback call. Record attempts before each actual operation and success only after it returns. A retained eligible body scope may record a distinct reuse when the chosen proven fact is consumed. The trace must not initiate any extra parser call or change the first-error path. Observe the direct helper cases below on both source images.

| Direct input state | Required deciding trace and result |
| --- | --- |
| Original root and body bindings differ, edited main part deliberately missing or malformed | Actual original lookup, UTF-8 and root succeed and the original body scope is used. Projection remains true. Edited lookup, UTF-8, root and body counters all stay zero. Show the corresponding legacy original body read and candidate reuse separately when the original scope fact is eligible. A qualified original fact can be supplied independently of an edited fact for this helper control. |
| Original root and body agree, edited main part missing | Actual original lookup, UTF-8, root and body scope complete. Actual edited lookup runs and fails with the original missing-main-source error. Edited UTF-8, root and body attempts stay zero. |
| Original root and body agree, edited part contains invalid UTF-8 | Actual edited lookup succeeds and the actual edited UTF-8 gate fails with the original error. The edited root and body attempts stay zero. |
| Original root and body agree, edited part validates as UTF-8 but fails the root reader | Actual edited root parser is entered after successful lookup and UTF-8. It returns the same first root parser error. Edited body attempts stay zero. Use bytes whose failure is genuinely at this boundary. |
| Original root and body agree, edited lookup, UTF-8 and root succeed, and edited scope is unqualified | The actual edited body parser runs exactly once. Use a well-formed body for successful fallback and a root-valid input with an incompatible, absent or malformed body for a real body-scan refusal. The result or exact error agrees with the original helper. A missing pair or a declined side never fabricates successful body proof. |

Tie the qualifying positive check to the same immutable receiver and bytes used to derive its original body scope. The failing and declined fixtures carry no fabricated scope facts. Unreachable edited input can be invalid in the first row because no edited proof is consumed. The public positive still proves the proposed ordinary paired path removes exactly two late readers. The public malformed and refusal controls remain mandatory to protect first-error order and unchanged-state behavior across the entire comparison pipeline, including earlier staging and paired reads.

### HLD impact

- docs/hld/03-architecture.md describes ephemeral same-source late bookmark body facts, with receiver provenance and original fallback.
- docs/hld/12-testing-strategy.md describes the exact late reader work sensitivity and namespace/error/output parity for this bounded reuse.
- docs/hld/14-development-backlog.md records Q3947 adoption and outstanding F-X294 criteria. F-X294 retains its regression gate.

### Risk routing

Apply contract closure for cached read facts, including every actual source publisher and physical receiver, and for shared Native/Python/CLI semantic behavior with held, fresh and reopened observations. Parser-adjacent namespace reuse earns the OPC and model reading and exact positive, fallback, opaque source and atomic refusal controls. Performance work requires the exact fixture and source, positive old-source sensitivity and the original ordinary timing method. See .claude/commands/design.md, .claude/commands/verify.md, .claude/skills/differential-testing.md, docs/hld/04-opc-and-packaging.md, docs/hld/06-presentationml-model.md and docs/hld/10-bindings-spec.md. Retain the integrated F-X294 Native, installed binding/CLI, typing, packaging, WASM and deterministic hash/pixel obligations under the existing consolidated gate. Expected API, serialization and baseline deltas are zero. Keep all 49 hash baselines. The adopted design precedes source edits, then independent microscope and scoped and integrated gates.

This amendment records design approval only. Product work, independent implementation review and all remaining actual numerical checks stay pending.

## Q-S961-INT-4013, Reuse the validated ordinal paragraph property results

The ordinary source projection establishes the empty property result once for every original paragraph ordinal. It passes that immutable ordered result slice to the subsequent bookmark projection on the same original model and snapshots. The bookmark projection borrows the exact optional raw property payload from each ordinal when it correlates retained slots. The first collector retains every original attempted parse and the first reported error. Pointer occurrence checks, marker qualification, ordered raw slot matching and the existing lazy writes stay on their existing publication path.

The scoped Native comparison completed both exact ordinary Run fixtures and all ten expected package comparisons on the held source. The beforeimage reached all four validation destinations per fixture and reported 1,600 duplicate property scans for the dense input and 4,000 for the sparse input. The candidate reached the same collector and qualifier calls with zero duplicate scans. The marker-bearing property and ordinary first malformed error cases passed on both images. All nine candidate controls, formatting and strict Clippy passed. The exact independent actual Native note has SHA-256 c705be0c0f520c26b9b8ecd00a6e013cb978a2e4fee7c2262f9bba4bc42545f9. The original final ordinary timing, hash and integrated verification remain the acceptance gates.

## Q-S961-INT-4170, Reuse the staged rejection footnote absence

In default Run comparison with a nonempty selected revision set, reuse one exact footnote absence result from the successfully normalized rejected output. The fact belongs to the same staged candidate after the real custody and tombstone projection checks. Consume it at the later rejection destination check. Preserve the original-side physical lookup and the ordering of the existing archive and publication checks. The normal destination check continues for note-bearing, empty selection, other policy and unqualified cases.

The original dense Run case reaches the late repeated clone, scoped reject, custody validation, projection and staged lookup once. The revised case keeps the original lookup and reaches none of those five repeated operations. Keep the note-bearing, ignored-note, empty-selection and first-error controls, including actual unchanged receivers and complete package bytes. Preserve the original four ordinary release-artifact rows and A294-6 as final gates.

Focused Native RED and GREEN controls joined 60 paired archives with equal complete bytes and valid ZIP CRCs. The independent actual evidence SHA-256 is `a9f33006efbbb034340c40ad47769209b497e956c6977b4e5322b4fb59e8ff49`. The no-clock work result gives no ordinary dense or sparse throughput qualification.

### HLD impact

- docs/hld/03-architecture.md describes the scoped rejection fact, owner and unchanged lookup order.
- docs/hld/12-testing-strategy.md covers five repeated operations, unchanged fallback and direct paired archive evidence.
- docs/hld/14-development-backlog.md registers the finding and its focused correction history.
