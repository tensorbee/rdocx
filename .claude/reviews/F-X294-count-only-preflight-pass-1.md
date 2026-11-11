# F-X294 count-only source preflight, pass 1

Independent reviewer: cell_picture_review. Implementation author: s96_parallel_readiness.

Verdict:1 defect,0 smells,0 nits. Count interpretation/runtime admission remains blocked by D1. This is a private diagnostic source/control review, not a production implementation approval or a build/runtime result.

## Immutable scope and authentication

Reviewed the complete two-file588-line overlay, actual copied source and relevant unchanged callers, count_driver.py, collect_counts.py, all five prepared synthetic control methods, the Native primitive control and BUILD_AND_ADMISSION.md. Read the complete approved F294 plan and frozen count-only proposal/spec. The canonical approved plan remains SHA `fc9d9ee05fc2f00ff257feb04850e53d40daefba0c22c59baf5a0104b1b7456e`.

Packet: `/private/tmp/rdocx-s961-f294-count-only-preparation-1`.

- MANIFEST SHA `c739890fd1a7a7445c24a049da9a03e63e65f7dee4a8bee6aa03a41af9184373`.
- SEAL SHA `46b1621ee84b1115ce7f7c629dff42f5cf221e5101517ddc6d3b74b533758b62`.
- REPORT SHA `53194c1c04222cad0fee3f4467787ebeb2edc27ccccb7b2ce8549da03b8a1369`.
- Full overlay SHA `baa6db04f49554e9b122a4bf8643cc0e9d9002e2cf4c9f2157e0eb4178ae4c6e`.
- Driver SHA `12e400a8a0d60a0b4dc22fa7963ba75b000dfd9cac2ac47531dedc4291368472`.
- Collector SHA `c19dae6e0242d534e090a85e4455eb8fbb78e6140595f7c1dd7f1e9fb7ce9ac7`.
- Synthetic controls SHA `cea2d8206465ecd950dcf9cf46b1fe8c5a51374d39cf221591505d5b6519f298`.

Authenticated all4522 manifest members against their lengths/hashes and all4505 retained original build-source files against BEFORE_SOURCE_MAP. The source maps identify exactly the two declared changed paths and4503 unchanged files. Actual instrumented Native comparison SHA is `cb9ad26155913fbba9eca42a0818d1c24fdad30f0541fe5c0273478a8eb8f8fc`. Binding SHA is `f1374f541e5d3211800435b3d4e74884c98d01cbc81b0ec796f2b6179a8a0520`.

The copied source is the authenticated5c764352 prefix. It is not current F290-integrated or final repaired source. The existing ordinary adab70/native4980707 subject is unchanged and distinct from the unbuilt private count artifact. Reused operative-plan, builder/input, target-install, proposal and ordinary-wheel pins matched their actual referenced files. No product import, compile, test, factory, synthetic control, target call or native action ran during this review. Only this private review artifact was written.

## D1: collector does not bind observer stream to its actual driver child or subject

**Locations:** `/private/tmp/rdocx-s961-f294-count-only-preparation-1/count_driver.py:134`, `:137`, `/private/tmp/rdocx-s961-f294-count-only-preparation-1/collect_counts.py:57`, `:64`, `:89`, `:103`.

The driver records an admitted subject kind and admission digest, but no actual driver PID. The collector derives its expected PID solely from the supplied observer stream, then checks the Native record against that same stream-derived value. It never joins that PID to the driver result or an actual child receipt. It also selects reference versus instrumented behavior from its own Boolean argument without checking the driver's recorded `admission.subject_kind`. Its functional equivalence key list excludes admission identity.

Consequently a complete same-row observer stream from a different diagnostic child can be paired with a functionally identical driver report without failing these checks. A private driver report can also be supplied in the reference slot with empty stderr, because the ordinary branch merely requires no observer records. These are source-derived acceptance counterexamples, not executed controls or claims that any actual evidence has been swapped. Hashing the four selected files at collector entry pins the selected combination but does not establish its original child/subject association.

The frozen proposal explicitly requires the Native/Python streams to join by actual child/call identity at `/private/tmp/rdocx-s961-f294-count-only-proposal-1/PROPOSAL.md:35`. BUILD_AND_ADMISSION describes fresh owned child streams and then invokes this collector at `/private/tmp/rdocx-s961-f294-count-only-preparation-1/BUILD_AND_ADMISSION.md:49`. There is no supplied outer runtime controller enforcing the missing driver-to-stream association instead. That controller/adoption stage is explicitly pending, so its future behavior cannot close the current collector source proof.

Minimum finite correction: persist actual driver PID before product work and require all observer records to match it, backed by the eventual actual owned-child receipt. Require reference and diagnostic report subject kinds/admission bindings to match their designated roles. Preserve the existing externally pinned route/admission and file hashes. Add source-only synthetic negative controls for a different complete stream PID and swapped/wrong subject admission, beside a valid matched control. The current positive synthetic report omits any admission/PID association at `/private/tmp/rdocx-s961-f294-count-only-preparation-1/test_count_collector.py:12`, so its present success would not prove this contract. No extra product cohort, timing call, public counter API or production source repair is needed to close this recorder defect.

## Other assessed categories

| Category | Assessment at this source-only cutoff |
|---|---|
| Actual counted producer work and counter arithmetic |0 additional defects. The P1 attempts/success/error/events and buffer deltas occur at the actual reader call, including the closing-body event and unchanged parser error mapping. P2 increments inside actual DP/backtracking/emission branches. Checked observer overflow invalidates counts. See copied `source/crates/rdocx/src/comparison.rs:60`, `:130`, `:177`, `:22309`, `:24581` |
| Source/error/order and output preservation |0 additional defects. The overlay keeps original readers, LCS tie/emission logic, native preparation/resolution order and binding Conservative publication. The counter code does not supply Source authority, skip a reader or select a production cache. Typing remains unproved until actual compilation |
| Caller/lifetime and phase attribution |0 additional defects. Binding scopes wrap the actual clone, before/native/after buffers, tuple and prepare/commit/install, retaining the local after-bytes temporary through the original comparison. Native phases classify real existing calls. Boundary entry counts and returned lengths are not represented as deep-clone or parser CPU work. See copied `source/crates/rdocx-py/src/document.rs:14977` and `:15008` |
| Public functional controls and primitive discriminator |0 additional defects. Driver uses actual Paragraph.replace_text, revision fields and accept_all/reject_all APIs, with successful setup required before the late exact refusal. Original AST construction and target are separate from clock nodes. Tiny DP dimensions and actual primitive range/error/duplicate assertions discriminate constant-entry proxies. Five synthetic methods and the Native control remain unexecuted. See `count_driver.py:112`, `:141`, `:169` and copied Native `comparison.rs:25110` |
| Structure, API and artifact-scope discipline |0 additional defects. Existing two Rust files only, existing Native test module, existing serde_json dependencies and no new public counter/feature/module. Ordinary/reference/private producer domains remain distinct in the proposed admission design. Actual new wheel/native/RECORD/route/build/control receipts are still absent and required, not inferred from this source review |
| Evidence and claims |0 additional defects. Syntax-only preparation is not compile/test success. There is no selected production repair, elapsed/RSS observation, causal fraction, ordinary timing credit, provider completion or Issue446 closure |

Pointer/length groups remain diagnostic address observations. They do not establish ownership or equality across ended borrows. Missing counts for RunSource, parents/namespaces, other readers, allocation/ZIP and serializer internals do not prove those costs absent. Any later causal interpretation must retain those explicit limits.

## Execution and final debts

D1 must close before count interpretation. The exact actual Native build/list/one primitive result, synthetic controls, private release build/install/RECORD/loader/adoption, every functional setup and reference/private output join remain pending. The provided build commands are a proposed finite producer sequence, not an executed or fully generated runtime controller. Actual Root leases and successful raw producer/admission receipts still precede execution.

All48 original prerepair calls and the separate required24 M/final-repaired calls remain held for the final consolidated campaign. No diagnostic count artifact is ordinary-timing admissible. Original79/5/407/437/445, F276, full native/schema/font/typing/package/WASM/hash/pixel and original consumer obligations remain unchanged. Diagnosis cannot complete F294 or select its production repair. This review pass ends with this report. No remediation was performed.
