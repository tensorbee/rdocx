# F-X295, affected source and count admission, pass 2

**Reviewed**: Readiness-authored frozen successor `/private/tmp/rdocx-s961-f295-local-preparation-2`, exact eight-path remediation and introduced effects. The unchanged full implementation assessment is inherited from actual pass1, not independently repeated or recredited.

**Verdict**: 1 defect, 0 smells, 0 nitpicks. Original D295-R1/R2/R3 are source-closed in their precise original scope. One introduced R2 custody defect remains. No source fixes, compiler, product import, test, collection or runtime execution occurred.

## Defects

### D295-R4, wrapping the existing workspace run hides and fails to retain its raw diagnostics

`.github/workflows/ci.yml:406`, `.github/workflows/ci.yml:421`, `scripts/test_sprint_workflow.py:122`, `scripts/test_sprint_workflow.py:133`, `scripts/test_sprint_workflow.py:136`, `scripts/test_sprint_workflow.py:163`.

The new workspace wrapper redirects the entire formerly console-visible workspace stdout/stderr to RUNNER_TEMP/f295-native-workspace. It neither tees nor emits the captured streams. On a failing workspace child, its only console diagnostic is the generic `F295 child failed: workspace` exception. The Test job's always-upload step retains only samples, and its earlier artifact step retains only the font-entrypoint paths. No path retains f295-native-workspace or its RESULTS/raw streams. Thus the new actual outcomes and a real whole-workspace failure's detailed Cargo/libtest output disappear when the hosted runner is retired.

This is introduced by routing the existing workspace execution through the recorder. Keep the single execution and fail-closed outcome parser, but make its actual raw logs and custody records accessible after both success and failure. An always-run retained artifact path is one concrete option. Do not rerun the suite to recover logs or add hosted execution to the LOCAL prefix. This is a source retention defect, not an observed hosted failure or a requirement to upload every large test executable.

## Original findings disposition

### D295-R1, source-closed

`crates/rdocx/src/document.rs:78268`, `crates/rdocx-oxml/src/document.rs:33385`, `crates/oxml-opc/src/package.rs:3836`, `crates/rpptx/src/lib.rs:42580`.

The ten new observer tests and two assertion helpers now carry debug_assertions cfg, conjunctive with their existing test/default-template context. Their bodies and predicates are unchanged. The observer declarations remain debug-only, and release Clone derives are unchanged. The new debug LOCAL cases therefore remain source-present in their required actual debug producer domain, while release libtests do not compile those missing-API calls. This is source applicability, not a release test execution or successful current check.

### D295-R2, original ignored-member gap source-closed

`scripts/test_sprint_workflow.py:102`, `scripts/test_sprint_workflow.py:174`, `scripts/test_sprint_workflow.py:214`, `scripts/test_sprint_workflow.py:226`, `scripts/test_sprint_workflow.py:11180`, `.github/workflows/ci.yml:406`.

The exact original unfiltered workspace/exclusion command is now executed once through the durable recorder, with only Cargo artifact JSON and noncolored harness-output transport added. Preceding Native collection remains no-run/list-only. Current workspace Cargo JSON selects the actual four root libtest producers by manifest/src/lib.rs, debug profile and feature scope. The prior collection source identity and retained artifacts are checked before the workspace execution. Actual workspace child success remains prerequisite to parsing.

The same f295_workspace_outcomes function is used by the CI consumer and its labelled mutation fixtures. It requires exactly one anchored line per expected full name, accepts only actual `ok`, and sends ignored/FAILED/missing/duplicate outcomes through the required validator. Final flattened membership contains all25 Native members. The existing binding execution remains separate. No second Native suite, hidden filtered test rerun or old-artifact runtime fallback was introduced. Actual PID/exit/argv/raw paths are recorded before postguards. Retention beyond the hosted runner still needs D295-R4.

### D295-R3, source-closed

`crates/rdocx/src/document.rs:19529`, `crates/rdocx/src/document.rs:19532`, `crates/rdocx/src/document.rs:19536`, `crates/rdocx/src/document.rs:19538`.

In libtests the failed-read arm performs the original A9 position query once, stores its after value, and shares that value between the new extent and original A9 observation. The same first error returns afterward. Outside cfg(test), an active debug observation is marked invalid when this failed-prefix extent is unavailable, without a new position query. No missing extent is qualified as zero. The successful arm keeps its old before/after values. The HLD03 clarification accurately describes those distinct domains. No parser, Source callback, budget, resource check or error policy is changed by this correction.

## Authentication and unchanged applicability

- MANIFEST52867e08cec693725d11353d5ccb3a8bd2eefa95fcd60be442d69416245a443a authenticates all39 members. HANDOFFc05879bfba92c9c65425dbdc09d619e8c1af5703eafd28338f14a5491ece5541 is the actual author handoff.
- Current full4626 source map33eef9ab79ca450421167f10095431a9152f3eb216f5940866a1a5d089a5db49 matches every worker file and exact tracked membership. HEADcfc3b52407ddc9287157cf2e026ec79313e49521 and immutable Base3072c2881806a54e2662d08bdbd76d12c731744d remain unchanged.
- REMEDIATION.patch849a8a2106b1f960913408794b84453d75603cf6fcbac6973a8497939e933f4c accounts for exactly four Rust owners, CI source/policy and HLD03/15. Its eight before files match source2, its retained current files match the worker, and all other4618 entries are exact. Existing31 names/predicates, public debug APIs, literal42+8 protocol, caps, original catalogue/issue source and HLD12 are unchanged.
- Controller run-local.pyf3580eb77548192a7c0b0a2496b750f1c24d34c89cfc46636d945d9961e73729, run-python-role.py and Word collection-reference applicability are byte-identical packet1. Only admission kind, current source map and external pins changed in INPUTScc2e97f746fe314b115f0ef46dbd18e040f9df3f7034b36166933ed1db7f6d69. All actual external/tool/config pins authenticate. Fresh successor local-1 is absent.
- The prior CHECK3/source2 result remains historical for its actual bytes. Current affected check, release-libtest applicability execution, all31 count/semantic outcomes, collection and policy mutations remain pending. No earlier typecheck is relabelled as current validation.

## Smells and nitpicks

Zero smells. Zero nitpicks.

## Not found and boundary

No additional introduced source defects found in the cfg correction, single-execution selected-outcome parser, its four same-parser refusal mutations, failed-reader shared-position/unknown handling, or admission rebinding. Unchanged correctness, Clone field order, parser/writer/Field/source/error schedules, numerical protocols, catalogue custody, binding visibility and full final debt retain pass1's bounded source assessment. No independent execution or new full implementation approval follows.

Source remains frozen. Actual LOCAL31,500+2 collection, custody/routing, scoped checks, clean affected microscope and integrated provider ancestry remain due. All original final functional/numeric/native/public/schema/typing/package/WASM/hash/pixel/F286/memory/consolidated-timing obligations remain. No hosted LOCAL prerequisite, allowance or status change is added.

Review ends with this file. Remediation belongs to a separately authorized author phase.
