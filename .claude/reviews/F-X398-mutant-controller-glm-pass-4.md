# F-X398 mutant controller independent audit, GLM pass 4

- Reviewer: GLM, resumed session ses_de7213973ffeu4n3m9SPrsZTjk, model dgx/GLM-5.3-Flash-EXL3, host opencode, 2026-11-26. This session authored only the ended pass2 to pass4 review reports. It authored none of the successor4 controller, tests, recipes or product and no successor repair.
- Mode: REVIEW. This pass wrote only this report. No controller or test import or execution, no Cargo, product source replay, target or saved binary access, no process query, cleanup, network or git mutation.

## Reviewed identity and verdict

Packet `.claude/scratch/F-X398-mutant-controller-review-input4-20261126`, manifest 638cd598d134ab78222efb77f7faf9d4b7e48665326fa33df36ac939c6a8a66b, 33 ordinary members, consumed per Root custody after spot recomputation. Audited candidates: controller.py f28ed2b06a61797055178064b4be562e04b56bc1a5c363aca4ddf43bdff524b1, 37065 bytes and pure_tests.py db302cd5c90b71434fdc41b7b6362e7ff93e5925c1c5f3d3e7b741132661b38c, 53431 bytes, matching ROOT-PROVENANCE originals in `F-X398-seven-mutant-controller4-20261126`. Root reauthenticated source13/config5 at b83aab4b and the admitted recipes3 manifest a1f9d54b935374b5433d3f067625e34294e84ab3aaf177211e79d26070769490. Author END with finish stop is included and matches the run2 receipt. Runtime status, honest: actual run2 is 23 cases, 192 assertions, 0 failures, exit 0, empty stderr, candidate hashes equal to the audited files. Run1 retained 182 passed, 2 failed plus a case exception on f21, and the author corrected the old-signature publication test double to the real attempt-dir interface. The corrected double still delegates its second call to the real `_write_final_receipt`, so the actual publication boundary, partial preservation, exclusive completion name and nonzero cancelled wrapper exit are all exercised against the real implementation, not waived. Mock results remain mock-only. All variants stay UNAPPLIED UNCOMPILED UNRUN, zero kills.

## Repair closure, verified in code

- Q1097. The run_cargo recovery span is a bounded region (controller.py:397-416). Recovery communicate and wait catch BaseException and record `recovery_interrupted_by` and `wait_unfinished_by` honestly, `_finalize_child_record` still runs and is shared by normal and exceptional exits (controller.py:317-334, 417), and the first cause is re-raised after finalization (controller.py:416). A real second SIGINT inside the span is collected by `_InterruptDeferral`, counted into the record as `deferred_interrupt_count`, and never silently dropped. f20 drives a genuinely started mock child whose wait and recovery are both interrupted and asserts all eleven children registered, launched flags, both interruption names, exclusive empty streams with matching hashes and honest exit (pure_tests.py:940-985). Closed.
- Q1098. The continuous restoration-to-receipt span runs inside one deferral region covering restoration, sealed status and publication (controller.py:743-813). Publication uses `_write_final_receipt`, which never overwrites: any partial file stays as evidence under its original name and the complete receipt is published under the next exclusive `RECEIPT-completion-NNN.json` name recorded in the receipt itself (controller.py:175-196). A direct KeyboardInterrupt inside publication is caught, the receipt completed, and the collected or original cancellation delivered only after consistent facts (controller.py:794-820). f21 proves partial preservation byte-exact, completion-002 with `receipt_file`, completed status, restored source and nonzero wrapper exit, and f22 sends an actual SIGINT to the own wrapper process and proves collection, count and handler restoration with the run still completing (pure_tests.py:988-1045). Ordinary long child work is never deferred, since the deferral exists only in the exit span and the recovery span. Closed.
- All 23 earlier obligations rechecked in the carried code and intact: manifest binding before maps (controller.py:222-231), pinned Cargo argv with flags before `--` (609-612, 623-626, 660-663, 672-675, 691-694), per-child PRE/POST full operand joins including exceptional exits (controller.py:434-522), good-image start guard (601-606), attempt-scoped staging with stale preservation (650, 750), whole known GOOD atomic restore and third-party refusal (744-793), unique exclusive raw streams and receipts, owned waited accounting only, M7 exactly the three existing strings on both channels with zero automatic credit (710-725). All 20 prior cases and strict assertions are retained in the 23-case roster.

## Findings

### Defects

None. 0 findings.

### Smells

None. 0 findings.

### Nitpicks

### N1, an interrupt during the launch call itself is recorded as a refusal-shaped outcome rather than an interruption

controller.py:382-387. The launch `except BaseException` returns `ChildOutcome(None, b"", b"")` without re-raising, so a KeyboardInterrupt striking inside the Popen window is recorded only as `launch_error`, `launched` stays False, the run then stops through the ordinary nonzero-exit path with `interrupted` False and status `STOPPED_PREREQUISITE_OR_ATTEMPT_FAILURE`. Consequence: the receipt is sealed and names the cause in `launch_error`, so no evidence is lost, but the run status misdescribes an actual interruption as a launch refusal, the same distinction Q1095 and this round's scope require. The window is microseconds wide and no fixture covers it. Recommendation: re-raise KeyboardInterrupt from the launch handler after recording, or set `interrupted` when `launch_error` names it. INT may accept the residual.

### N2, only the first publication attempt guards against non-interrupt failure

controller.py:796-813. The primary publication call catches only KeyboardInterrupt, so an OSError inside `_write_final_receipt` (for example an unwritable attempt directory) escapes the finally, discards the sealed receipt and replaces whatever original cause was in flight. The retry path at controller.py:809-813 does catch Exception and records `publication_completion_error`, so the asymmetry is only on the first attempt. Consequence: a bounded evidence-loss window on an ordinary filesystem error, with raw stream files still retained. Recommendation: catch Exception on the first publication attempt with the same `publication_completion_error` record. No wrong credit is possible either way.

## Categories with zero findings, explicit

- Product source findings: 0. fbc4 comparison, 1861577 bytes, not replayed. Ended full3, affected4 and INT reviews and fresh rustfmt, strict Clippy and fmt are consumed.
- Drift findings: 0. Recomputed copy hashes match ROOT-PROVENANCE and the supplied manifest.
- Oracle widening findings: 0. M7 keeps exactly the three strings, configured premises text never proves admission, manual INT qualification from future raw output remains required.
- Emulated or fabricated runtime results: 0. Nothing was executed by this reviewer.
- Failed-run handling findings: 0. The run1 f21 failure is retained with its tool proof, the correction strengthens the test double toward the real interface and waives no observable guarantee.
- Deferral policy findings: 0. The one bounded cancellation policy spans both related windows, handler restoration is proven, and no infinite retry or unrelated forced-termination guarantee is demanded.

## Not found

No process sweep, no direct binary execution, no overwrite of attempts, receipts, refusals or raw streams, no suppression of ordinary long-child cancellation, no planned or unfinished child counted as completed, no deletion of evidence, no fixture leakage into the live worker, and no automatic kill path anywhere in the two audited files.

## Pending debt

Actual seven GOOD bodies, all seven variant applications, compiles and sole bodies, manual INT semantic qualification against the actual4ADMITTED and Earlier premises, scoped acceptance, integration and all final gates remain pending. Zero kills exist. INT final acceptance of this exact script precedes any real execution grant.

## Summary counts

- Defects: 0. Smells: 0. Nitpicks: 2 (N1, N2). Q1097 and Q1098 verified closed, all 25 adopted obligations accounted for.
- Disposition: INT registers or accepts the two bounded residuals, GLM remediates separately toward 0D0S0N, then INT final acceptance precedes any real execution.

End of review pass. Control returns to Codex INT.
