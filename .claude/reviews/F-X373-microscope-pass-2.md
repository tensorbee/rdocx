# F-X373, implementation microscope, pass 2

**Reviewed**: Full current working implementation against claimed Base570b2265b59522d3de91f45cedb7d6d85c962144, including the incremental D1/D2 remediation. Four tracked paths,454 insertions and56 deletions. COMPLETE.patch exactly matches the live working diff. Branch work/f-x373-codex and HEAD remain unchanged.

**Reviewer**: /root/contract_360_fresh. I authored the earlier independent design assessment and microscope1 findings, but no F373 implementation or tests. Actual implementation author ctx_terminal is distinct.

**Verdict**: 0 defects,0 smells,0 nitpicks. Both pass1 findings are closed for this reviewed implementation. This is an implementation assessment, not preparation, integration or final sprint approval.

## Defects

0 defects.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Pass1 findings closure

D1 is closed. `scripts/sprint_workflow.py:4837` restores the original handler, then the original mask is restored before the captured flag is drained at4844. The flag check now follows final persistence and both closes. No later call to this installed capturing handler exists after successful restoration. A restoration exception itself follows the primary-error path. The late-final-fsync test invokes the installed handler only after the mock child has completed (`scripts/test_sprint_workflow.py:13687`), so it reaches the former failing window rather than the earlier spawn check. Assertions at13714 verify restored signal state, actual fake wait calls, zero signals and the InterruptedError. The separate prior-error partner verifies the identical original OSError is preserved.

D2 is closed. Expected TimeoutExpired handling is local to the actual case-child wait at `scripts/sprint_workflow.py:4760`. An initial identity-observer TimeoutExpired reaches retain_error through4768, preserving its exact object instead of setting the case timeout. The new test asserts original-object identity and timed_outFalse at `scripts/test_sprint_workflow.py:13723`. The older opposite-order timeout-observer-error control remains intact: actual case-wait timeout first, cleanup observation OSError second, expected timeout classification retained and cleanup unsafe. The result keys and caller's unsafe-cleanup rejection remain unchanged.

## Independent scope checks

Rechecked exclusive no-follow lease creation before Popen, descriptor-only primary persistence before fallible observation, no supervisor-added blocked TERM at spawn, preblocked-TERM refusal, deferred parent interruption through launch and cleanup, error precedence, monotonic case deadline and separate bounded grace. Traced actual PID/PPID/UID/PGID/start qualification, fresh identity equality plus unreaped-child requirement before TERM, absence of KILL, finally waits, fast-exit handling and retained unsafe state for unknown identity, unresolved waits or surviving groups. No additional correctness or exception-path defect found.

Rechecked compatibility_execute, result/report validation and unsafe-lease rejection. Cleanup remains separate from specimen assertion success and native acceptance. No result-schema, frozen corpus, source/install guard, CI route, public API, Rust/native, Source authority, quota or baseline change was introduced. Structure remains within existing files and the existing test method. OOXML and schema behavior are unchanged and outside this Python workflow diff. HLD15 describes the repaired pending-stop and timeout boundaries without claiming completed final acceptance.

## Evidence and limits

Authenticated all23 remediation manifest members by SHA, size and mode. Manifest SHA7b3cd6488465522382904226a0752e3e6a25165ffad0b2d0b721a61bdeebc354. Inspected the actual safe RED log: one test with two independent assertion failures on reviewed95319, including D1 ordinary return and D2 false timed_out classification. The prior-error partner passed separately. The exact test file bytes are unchanged between RED and fixed GREEN. Focused fixed evidence reports one test passing in1.092s.

Fullpolicy3 reports256 tests with2 skips in116.818s, session83143exit0. Its raw logs contain all three finding controls and12 older mock controls. The two real owned-child controls are distinct: success PID6387 exits0 without signals, timeout PID6392 exits23 through its TERM sentinel, with TERM unblocked, actual wait, group absence and safe cleanup. Ignored-TERM and identity/failure controls remain mocks. No real ignored-TERM leak or unrelated signal was used. Four-file pre/post guards are recorded, and current live SHA/size/mode/mtime independently match the recorded prepolicy3 source catalog. Diff/prose/adapter checks each have recorded exit0.

Independently compared original and current test-method source slices using AST locations:256 methods remain,255 other bodies are byte-exact, only the intended existing timeout method changed. Original24packet, fullpolicy1/2 and pass1 remain historical. The earlier helper excerpt is not current Source authority. No runtime replay, workflow import, signals, Cargo, source edit or remediation was performed during this review. Integrated policy, CI/native, Word, bindings, SemVer, F286, hash49 and full sprint gates remain due.

## Authentication and return

INPUTS SHA2e71af9cbd82eecaff6b1a1ebbd01c904591adfea5f2535d728c4980ec4a4400. Independently streamed all5,137 files/144,655,490 bytes before and after review with0 mismatches both times. Current helper4c2abde20ad682f71e0cace3062b99db1d5ac64e8caa0489bc040d1a768e5e7a, tests1510e55e11993dba8c8f9a575d8ec2d0ef2cdab3580053b0c41b5cfc97689519, HLD15bfecbbed3f0818bf521fa14368b22525249d8da4265d5a499deada4ea0f15780 and approved plan3d4146ee24501bbe06bc54119eda82ad202b9915b802dbdab1c5ff382dddc2c8 are pinned to this pass.

Only this designated worker report was written. Review ended upon writing it. All review holds returned to Root. No preparation, commit or approval action was performed.
