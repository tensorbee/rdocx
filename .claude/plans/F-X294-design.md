# F-X294, Repair default and sparse comparison throughput regression

**Status**: approved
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
