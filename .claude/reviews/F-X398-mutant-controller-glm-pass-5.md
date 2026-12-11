# F-X398 mutant controller independent audit, GLM pass 5

- Reviewer: GLM, fresh session ses_de6437290ffeeHbQoMzj1cLCSO, model dgx/GLM-5.3-Flash-EXL3, host opencode, 2026-11-26. This session authored no controller, tests, recipes, product, repairs, launcher or prior report. The prior review5 session was interrupted before any report existed. Maximum two GLM, this reviewer plus the F395 author. Codex coordinates and final reviews.
- Mode: REVIEW. This pass wrote only this report. No controller or test import or execution, no Cargo, product source replay, target or saved binary access, no process query, cleanup, network or git mutation.

## Reviewed identity and verdict

Packet `.claude/scratch/F-X398-mutant-controller-review-input5-20261126`, 37 ordinary members, HANDOVER cd4a198b read first. Audited candidates: controller.py 8b2e3f23f1e3dfbf01594c75f58462c1345895e4e78c6fd741351fed4127c892, 40426 bytes, 904 lines and pure_tests.py abaffcce7ac54cc207e9165c6ec0099ddbc610b6f1386f86a7fb591a902f7a1c, 61065 bytes, 1246 lines. Both recomputed by this reviewer against ROOT-PROVENANCE and matched. Recipes3 manifest a1f9d54b unchanged and RECIPES3-MANIFEST hash reverified. Author END msg_219b16ab40011QXIvTLRO7HTI2 finish stop is present. Actual pure run1 is 26 cases, 217 assertions, 0 failures, exit 0, empty stderr, candidate hashes equal to the audited files, command exactly the authorized noclobber form. The seven GOOD native bodies passed under Root's read-only batch in NATIVE-GOOD-ROOT-PROOF.json. That is product GOOD evidence only, it does not execute or admit the mutant controller and supplies no kill or integration credit. All seven variants remain UNAPPLIED UNCOMPILED UNRUN, zero kills. Passing mocks are not independent closure.

## Repair closure, verified in code

- Q1101/N1, interruption during launch. controller.py:400-418 catches the launch failure, records utc_ended, duration, launch_error and exit None, and for a KeyboardInterrupt records `launch_interrupted: true`, `start_state: "unknown-not-launched"`, sets receipt interrupted and re-raises the original first cause. run_variant then seals STOPPED_INTERRUPTED with full restoration (controller.py:759-761, 775-825). A genuine launch refusal keeps the noninterrupted refusal-shaped outcome and the ordinary stopped path (controller.py:418, 649-650). The unknown start ownership is recorded truthfully and never implies a launch or completion. f23 drives the real window through the actual Popen double, asserts the first and only command record, launch_interrupted, honest start_state, launch_error naming the cause, launched False, exit None, zero launcher calls, zero raw stream files, restored good source and zero kill credit (pure_tests.py:1101-1134, 366-380). No weakening of the prior distinction Q1095 requires. Closed.
- Q1102/N2, ordinary publication errors. The first publication attempt now catches Exception symmetrically with the retry (controller.py:846-863): it records publication_completion_error without replacing any earlier first cause already in the receipt, runs one bounded retry under the next exclusive name, and after the span delivers the original error truthfully (controller.py:867-870). No promise of publication on an unwritable filesystem, every retained fact stays on disk, and no false qualification exists. f24 proves one retry completes the complete receipt under RECEIPT.json with the error history recorded, run truth COMPLETED_RAW_RECORDED preserved and no false interruption claim (pure_tests.py:1137-1162). f25 proves both attempts failing leaves no receipt, exits nonzero with the original OSError delivered on stderr, all eleven raw stream files retained and the source restored (pure_tests.py:1165-1187). The retry-success path still raises the recorded original error after the span, which is the documented conservative nonqualification and waives nothing. Closed.
- Exit invariant reassessed. The one bounded deferral still spans only the restoration-to-receipt completion span (controller.py:775-863) and the run_cargo recovery span (controller.py:428-447). Ordinary child work is never deferred, the handler is restored on exit (controller.py:183-190), the collected count is delivered as the original cancellation only after the complete immutable receipt exists (controller.py:871-874), and no planned or unfinished child is counted as completed. f23 adds no new deferral window and none was needed.

## Earlier obligations, rechecked in the carried code

All prior obligations remain intact in this whole-file audit: manifest identity bound before any map (controller.py:243-249), packet member authentication (251-256), variant roster and inverse-drift checks (265-277), env20 absence fail closed (292-312), pinned Cargo argv with flags before the separator (641-644, 655-658, 692-695, 704-707, 723-726), per-child PRE/POST full source13 and config5 joins including exceptional exits (465-553), good-image start guard with third-party refusal (633-637, 799-807), unique attempt refusal (556-568), attempt-scoped apply and restore staging with stale preservation (678-684, 780-784), whole known GOOD atomic restore with verification (777-798), unique exclusive raw streams bound before launch (376-394), registered-before-launch with started-child retention (383-447), M7 exactly the three strings on both channels with recorded premises and zero automatic credit (742-756), immutable exclusive receipts and refusals (193-237), frozen expected map (571-582). No assertion was weakened and no fixture lost its discriminating observation. The f1 through f22 roster keeps its strict assertions, and pure_tests.py:1190-1207 lists all 26.

## Findings

### Defects

None. 0 findings.

### Smells

None. 0 findings.

### Nitpicks

None. 0 findings.

## Categories with zero findings, explicit

- Product source findings: 0. fbc4 comparison, 1861577 bytes, not replayed. Full3, affected4 and INT reviews and fresh rustfmt, strict Clippy and fmt remain applicable on comparison and are consumed unchanged.
- Drift findings: 0. All recomputed packet and candidate hashes match.
- Oracle widening findings: 0. M7 keeps exactly the three strings on both channels, configured premise text is not admission, and actual4ADMITTED with Earlier premises requires future raw manual INT classification with zero automatic kill credit.
- Emulated or fabricated runtime results: 0. No controller, fixture or product workload was executed by this reviewer. Read-only hash utilities did execute, and the report-only prose and hash gate runs on this final file. No failed successor5 mock run exists. Historical failed predecessor runs remain historical.
- Deferral and interruption findings: 0. The whole interrupted exit invariant holds across launch, wait, recovery, restoration and publication windows without a new framework.
- Evidence handling findings: 0. No deletion, no overwrite, no fixture leakage into the live worker, no target or artifact filesystem queries.

## Not found

No process sweep, no direct binary execution, no attempt overwrite, no suppression of ordinary long-child cancellation, no automatic kill path anywhere in the two audited files, and no credit claimed from the Root native GOOD batch. Missing author HANDOVER or unperformed future runtime is not a code finding.

## Pending debt

Actual seven GOOD bodies are recorded as passed by Root's read-only native batch. All seven variant applications, compiles and sole bodies, manual INT semantic classification, scoped feature completion, integration and all final sprint gates remain pending, with zero kills. INT final acceptance of this exact script precedes any real mutating execution grant.

## Summary counts

- Defects: 0. Smells: 0. Nitpicks: 0. Q1101 and Q1102 verified closed in code and discriminated by f23, f24 and f25. All adopted obligations accounted for, the 26 case roster retains all prior strict cases.
- Disposition: Root final acceptance of this exact script precedes any concrete mutating grant.

End of review pass. Control returns to Codex INT.
