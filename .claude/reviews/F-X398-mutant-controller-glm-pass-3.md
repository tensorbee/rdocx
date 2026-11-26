# F-X398 mutant controller independent audit, GLM pass 3

- Reviewer: GLM, resumed session ses_de7213973ffeu4n3m9SPrsZTjk, model dgx/GLM-5.3-Flash-EXL3, host opencode, 2026-11-26. This session authored only the ended pass2 report. It authored none of the successor3 controller, tests, recipes or product, and no successor repair.
- Mode: REVIEW. This pass wrote only this report. No controller, test or code import or execution, no Cargo, product source replay, target or saved binary access, no process query, cleanup, network or git mutation.

## Reviewed identity and custody

Packet `.claude/scratch/F-X398-mutant-controller-review-input3-20261126`, manifest SHA-256 b3f3b9365a09f218366fae58bcc9f2aefbc38bf22f3e87567c2849bc876ea78a, 26 ordinary members, consumed per Root custody after spot recomputation. Audited candidates: controller.py d40ef083d7597af50bfea8c31002756b0d73ae59f7ff2a004937e69d38339afc, 30281 bytes and pure_tests.py 6ed235f17c6c5f531d6060a1787aae654a02982c81d54e2ed72ec6d8904d03a1, 43752 bytes, both matching ROOT-PROVENANCE originals in `F-X398-seven-mutant-controller3-20261126`. Root reauthenticated source13/config5 at b83aab4b and the admitted recipes3 manifest a1f9d54b935374b5433d3f067625e34294e84ab3aaf177211e79d26070769490. Author ses_de6f68ee2ffeDnIzt2HqlbCxch ended separately, not asserted here.

Runtime status, honest: the actual second mock run, 20 cases, 164 assertions, 0 failures, exit 0 and empty stderr, is Root authenticated with candidate hashes equal to the audited files. The retained first run shows 163 of 164 with the single f19 strict stdout-byte assertion failing, exit 1, controller unchanged (same d40ef083 hash in both receipts) and the exact one-line diff moving the expected bytes to the literal backslash-n the mock actually writes. That correction retains full strict byte equality against the configured mock output, consistent with the existing f9 and f16 conventions, and waives nothing. Mock results remain mock-only evidence. Actual7GOOD bodies, all variants, semantic qualifications, scoped completion, integration and final gates stay PENDING, zero kills, every mutant UNAPPLIED UNCOMPILED UNRUN.

## Repair closure, verified in code

- Q1095/INT-D1. run_cargo registers the command record with both unique ordinal raw stream names before launch (controller.py:255-275), retains the real Popen handle (controller.py:277-280), records launch refusals distinctly with launched False and no raw files (controller.py:281-287), and on a wait interruption finalizes the waited outcome, times and both streams before re-raising the original exception (controller.py:288-320). f19 starts the owned mock child, which produces output, interrupts the wait on the sole body and asserts the stopped receipt keeps all eleven registered commands, the launched flag, argv, exit 0, wait_interrupted_by, and both raw stream files with matching hashes (pure_tests.py:814-867, helper at 267-281). The earlier CRASH_EXTRA raise-before-launch limit is explicitly respected. Closed.
- Q1092. The finally restoration window catches KeyboardInterrupt, seals FAILED_RESTORATION_UNKNOWN_INTERRUPTED with restored_to_good False and interrupted True, first-cause phases preserved (controller.py:666-677). f18 interrupts during restore staging specifically and proves the honest unsealed-restore state can never be admission (pure_tests.py:788-811, helper 253-260). Closed.
- Q1093. Apply and restore staging names carry the full exclusive attempt identity (controller.py:550, 640), so a stale variant-only tmp cannot block a fresh attempt, and stale files are never deleted. f17 proves both non-blocking and byte-for-byte preservation (pure_tests.py:765-785). Closed.
- Q1094. default_success_fixture is the single launcher configuration point (pure_tests.py:348-353), used by f7 through f14, f17 to f19, with no double configuration remaining anywhere. Closed.
- All 19 earlier adopted repairs rechecked in the carried code and remain intact: manifest binding before maps (controller.py:148-157), pinned Cargo argv (509-512, 523-526, 560-563, 572-575, 591-594), per-child PRE/POST full operand joins including exceptional exits (controller.py:336-424), good-image start guard (501-506), whole known GOOD atomic restore with third-party refusal (633-683), immutable exclusive receipts and refusals, zero kill credit, and the exact three-string M7 oracle on both channels (610-624).

## Findings

### Defects

None. 0 findings.

### Smells

None. 0 findings.

### Nitpicks

### N1, a second KeyboardInterrupt during run_cargo stream recovery escapes without finalizing the started child

controller.py:298-308. After a wait interruption, the recovery `communicate(timeout=60)` and `proc.wait(timeout=60)` are guarded by `except Exception`, which does not catch a fresh KeyboardInterrupt. A second interrupt in that window propagates immediately, leaving the started child's record without exit, hashes or raw files, the exact evidence gap Q1095 closed for the single-interrupt case. Consequence is bounded: the outer restoration and receipt sealing still run, the child is unlinked from no process, and no wrong kill is possible. Single interrupts, the realistic case, are fully covered by f19. Recommendation: catch BaseException in the recovery wait so stream finalization survives any second interruption, or have INT accept the bounded residual.

### N2, an interrupt between the finally block and receipt writing still escapes without sealing

controller.py:685-688. Q1092 covers the restoration window, but a KeyboardInterrupt delivered after the finally completes and before or during write_receipt still exits run_variant with no sealed receipt. The window is microseconds wide and every owned child and join is already recorded in memory only, so the attempt directory would hold raw streams without a receipt. No wrong credit is possible. Recommendation: bound this with the same treatment as Q1092, or have INT record the residual as accepted.

## Categories with zero findings, explicit

- Product source findings: 0. fbc4 comparison, 1861577 bytes, was not replayed. Ended full3, affected4 and INT reviews and fresh rustfmt, strict Clippy and fmt are consumed.
- Drift findings: 0. All recomputed copy hashes match ROOT-PROVENANCE and the supplied manifest.
- Oracle widening findings: 0. M7 keeps exactly the three existing strings, premises text never proves admission, and semantic qualification stays manual INT from future raw output.
- Emulated or fabricated runtime results: 0. Nothing was executed by this reviewer.
- Failed-run handling findings: 0. The mock1 failure is retained, attributed, and repaired by a fixture byte correction, not an assertion waiver.
- Speculative hardening or unrelated work: 0.

## Not found

No accounting sweep, no direct binary execution, no overwrite or reuse of attempts, receipts, refusals or raw streams, no automatic retry or variant fallthrough, no kill credit path, no deletion of fixture or attempt evidence, no live worker leakage from fixtures, and no widening of the M7 oracle or premises semantics anywhere in the two audited files.

## Pending debt

Actual seven GOOD bodies, the seven variant applications, compiles and sole bodies, manual INT semantic qualification of real future raw output against the actual4ADMITTED and Earlier premises, scoped acceptance, integration and all final gates remain pending. Zero kills exist. INT final acceptance of this exact script is required before any real execution grant.

## Summary counts

- Defects: 0. Smells: 0. Nitpicks: 2 (N1, N2). All four Q1092 to Q1095 repairs verified closed, all 23 adopted obligations accounted for.
- Disposition: INT registers or accepts the two bounded residuals, GLM remediates separately toward 0D0S0N, then INT final acceptance precedes any real execution.

End of review pass. Control returns to Codex INT.
