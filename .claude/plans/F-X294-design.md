# F-X294, Repair default and sparse comparison throughput regression

**Status**: approved
**Sprint**: S96.1
**Size**: L
**Depends on**: F-X284, F-X291

## Problem

Issue446 comment6739409618 reports a comparison slowdown independently of word-fragment output growth. Both400changed of400paragraphs and100changed of1000paragraphs regress in run and word modes. The reported run output XML remains152KiB and148KiB across the two versions. F-X291's word emission repair therefore cannot establish that default-run preparation is repaired. The current full public Python boundary includes cloning, before/after serialization, native comparison, diagnostic conversion and conservative owner publication at `crates/rdocx-py/src/document.rs:14939-15000`.

The native pipeline separately prepares both inputs at `crates/rdocx/src/comparison.rs:1137-1138`, builds physical source/owner inventories, emits revisions, and proves accepted/rejected destinations at1600-1755. `comparison_input` at3441 stages the package and parses the actual main source. `normalized_package` at6967 reads the current physical source and every relevant story. These are actual costs and safety boundaries, not yet measured bottleneck attributions. No new benchmark or repair has executed.

## Spec reference

- `docs/hld/14-development-backlog.md`, F-X294, its original four-row scope and regression gate.
- `docs/hld/03-architecture.md`, comparison physical ownership, attributed source and accepted/rejected destination proof.
- `docs/hld/04-opc-and-packaging.md`, “Checked Word operation source ownership”, exact resource/error and source-preservation rules.
- `docs/hld/10-bindings-spec.md`, “Python Word document operations” and comparison granularity, mutation and held-owner policy.
- `docs/hld/12-testing-strategy.md`, “Word document-operation parity controls” and identified build/profile, ordinary artifact, raw sample and bounded-work requirements.
- `.claude/plans/F-X272-design.md` and `.claude/plans/F-X279b-design.md`, existing field/revision preservation, split-run equivalence and postcondition contracts. Their completed historical status is unchanged.

## Approach

Once this draft is approved, its initial scope is the finite diagnosis package below, with no production optimization lease. F-X284 must actually complete its authenticated opening review and genuine local provider checkpoint. F-X291 must actually complete its local shape/source/installed/CLI/microscope/scoped integration checkpoint before this claim, separating word emission from shared preparation. Approved provider contracts allow drafting, not implementation.

Authenticate ordinary0.16.4, released M0.17.0 and the F-X291-integrated pre-repair ordinary artifact. Freeze each version's actual factory/config/input bytes and changed indices outside the public clock, recording actual producer differences rather than silently substituting another input. The user's2026-11-10 ordering keeps current focused diagnosis count-only and functional while other projects may compile. Preserve the frozen pre-repair artifact for the original0.16.4/M and M/pre-repair pairs, and collect those pairs plus the required M/final-repaired pairs in the consolidated campaign after performance source changes are integrated. Every original four-row, three-fresh-alternating-pair protocol and min/median/max remains unchanged. The original outcomes remain800or200new records, default/explicit Run agreement, unchanged/old-revision owner preservation and exact accepted/rejected destinations. Old reported timings are not current observations or absolute budgets.

If causal separation requires private instrumentation, its initial scope is only the existing PyDocument.compare clone, before-to_bytes, native compare, after-to_bytes, diagnostic tuple and prepare/commit/install stages, plus Native comparison_input(self/edited), tracked emission, resolved_package(accept/reject) and normalized_package(edited/original). Current diagnosis records actual side/operation/traversal counts and already-produced input/output bytes, without elapsed clocks or RSS claims. Do not add semantic getters, replace a Source read or infer a traversal bound from a constant entry count. Use a separate source-pinned diagnostic artifact, actual successful build and complete effective profile, with actual source/control review before execution. Observer/configuration costs stay disclosed. Counts do not replace final ordinary-artifact timings.

Any measured redundant producer may justify a later production repair. Before product edits begin, revise this plan with the exact existing callable/result and immutable source/bindings/options/role lifetime, invariant, real full fallback, fixed files, genuine predecessor RED, different discriminator, checks and definitive HLD impact. Apply actual independent review/contract closure and approval. Current source preparation, destination postconditions, Source/Field/resource/error and conservative publication contracts stay unchanged. An unselected cache or general comparison rewrite is not authorized.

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

F-X284 and F-X291 remain pending. Their actual source-integrated genuine local checkpoints, not review labels or design approval alone, gate this claim. F-X291 retains its exact Native/installed Python/CLI functional source/shape proof, zero-finding independent microscope, scoped evidence and integrated ancestor, with named final rider debt.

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

No timing, product import, build, test, new native action or implementation has executed for this draft. The initial diagnosis contract is concrete without selecting a production repair. Its observation transport and any private phase instrumentation require actual admission/control review before execution. A later production revision must name exact local old-source RED/fixed GREEN tests and source statements before that repair begins. Missing current observations are execution work, not a new user budget question.

## HLD impact

None for the initial observation/diagnosis-only scope. It changes no product intent. A later precisely selected production repair must revise this section to the actual definitive current-intent file list before approval. No speculative HLD mechanism or timing-history rewrite is authorized.

## Risk routing

Initial diagnosis triggers performance/build/artifact/semantic applicability and changed private recorder admission controls. Pin original four-row workloads, full public clocks, ordinary producer/import/profile identity and actual destinations. Private phase instrumentation must preserve actual source reads and independently disclose its source/configuration/observer cost, with actual source/control review before execution.

No product parser, cache, PyO3/API, publication or resource behavior change is authorized now. A later precise production revision must route its actual diff through all applicable original cached-fact/shared-consumer/parser/binding/Source/native/typing/package/WASM requirements before that repair begins. Existing final independent gates remain due once in the integrated union.

## Hash harness

Expected unchanged beyond any separately reviewed F-X291 output change. A timing optimization grants no new behavioral baseline delta. Investigate every unexpected key, and retain deterministic font mode for the final hash/pixel union.

## Implementation checklist

- [ ] Approve all eleven bounded initial contracts, preserving actual dependencies and exclusive source ownership.
- [ ] Complete actual F-X284 and F-X291 provider checkpoints before claim.
- [ ] Authenticate full issue body/comment, all four workload rows and actual0.16.4/M/current ordinary producer subjects.
- [ ] Validate fixed fixtures/options/clock and observation-transport negative controls, then capture all raw diagnosis with no favorable retry.
- [ ] Review any private phase instrumentation and actual source/profile/build evidence before interpreting it.
- [ ] If causal work identifies a repair, revise/review/approve exact source mechanism, genuine RED/GREEN, different discriminator and HLD list before product edits.
- [ ] Preserve all Source/error/field/revision/publication contracts and later actual scoped gate/microscope.
- [ ] Qualify final ordinary repaired source and all affected final union obligations. Diagnosis alone cannot complete this story or close Issue446.

## Open questions

Q-S961-01 and Q-S961-02 are answered by the user. On2026-11-10 the user selected focused diagnostics first, could not guarantee a compiler-free host while other projects build, and requested one consolidated timing campaign after performance changes. This adopts count-only current diagnosis and defers all original qualifying elapsed observations without omitting them. The initial diagnosis contract still does not select or license a production repair. Any exact causal producer, local sensitivity tests and current-intent HLD changes require a revised/reviewed closed contract before product edits. No native/numerical gate is waived.

## Timing-order and execution checkpoint, 2026-11-10

Actual F-X284/F-X291 local provider completion precedes this claim. Ordinary0.16.4 and M have authenticated hosted producer/source/wheel linkage, with unavailable numeric hosted build exits retained as null. The initial current subject is the actual5c764352 source prefix and ordinary optimized wheel `adab70a02940c5287582594678b5c642ddc6e27ff02f16f364da7e8c1a7f8eff`, native `4980707d0242e35319d134271e99aeb4c60e0c1fd5335c6bee74e498ad8a5970`. It is not the later F-X290-integrated or final repaired artifact. Its actual build/source proof, fresh target installation, three controlled routes, nine recorder controls, eight new untimed factories and four authenticated historical M factories remain separate applicable observations. Three focused monitor controls also passed. Their synthetic windows are not real host admission or comparison timings. No deciding timing call has run.

The user-approved ordering changes when elapsed protocols run, not their consumers, samples, input history, source authority or interpretation. Keep all48 original pre-repair diagnostic calls and the required24 M/final-repaired calls available as separate cohorts in the final consolidated campaign if a production repair is implemented. Each cohort keeps its original three alternating pairs per row, fresh processes, original public clock and full postconditions. Current work counts and functional sensitivity controls may establish a causal candidate before those elapsed observations. A later exact repair still needs a closed reviewed contract before source edits, and F-X294 cannot complete without final interpreted ordinary outcomes.

## Operative bounded diagnosis-first work package

The Approach, behavior and sampling contract, dependency readiness, Test plan and HLD impact above define the single initial diagnosis scope. No production optimization is selected or authorized. Actual F-X284/F-X291 checkpoints gate claim, and a later precise revised/reviewed approved mechanism gates product repair. Every original A294acceptance obligation remains due. Diagnosis is not regression repair, feature completion or Issue446closure.

## Initial contract approval, 2026-11-09

Codex completed the canonical semantic contract closure and approved the finite initial scope specified above. Both user scope decisions are preserved. Existing callable consumers, imported states, payload/owner/lifetime boundaries, acceptance criteria, local/final evidence, actual dependency status, risk routing and definitive initial HLD impact were reconciled against released M. Historical preparation wording describes its earlier stage and does not override this approval. Approval supplies no execution, actual provider completion or final acceptance. Any production repair outside the precise approved scope requires a revised closed and reviewed contract before product edits. The actual opening F-X284 checkpoint still precedes product implementation.
