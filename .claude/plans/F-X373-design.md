# F-X373, Persist compatibility child leases before observation and qualify graceful cleanup

**Status**: completed
**Sprint**: S96.1
**Size**: S
**Depends on**: none
**Test gate**: regression

## Problem

Current scripts/sprint_workflow.py:4664-4723 writes a child PID/identity lease only after fallible ps. Cleanup then sends group signals without a successful identity observation, including after a completed wait. The current mask block around Popen also adds SIGTERM to the spawn context. Q-S961-INT-107 registers these three parts of one supervision invariant. Root's two real-function probes use mocked process/signals, with actual calling-thread mask observation. They show control flow, not a real wrong-target incident or actual child inheritance outcome. Source SHA90de54ac6e1de30793b630f3f19a8caefdc999a2b7def22b202552e977d246d4 and immutable observations are in /private/tmp/s961-process-supervisor-q107-observation1.

## Spec reference

- docs/hld/15-build-and-toolchain.md, CI job matrix, current finite compatibility process execution at1217-1226 and bounded retained evidence.
- .claude/commands/verify.md, Build/artifact/semantic outcome at34-55, actual child status and source identity separate from transport.
- S96.1 standing primary-Popen receipt, actual ownership, finally-wait and qualified TERM20 constraints. No KILL escalation or unrelated process cleanup.

## Approach

Repair the existing compatibility_process(argv: list[str], cwd: Path, env: dict, timeout: int, log: Path) -> dict. Keep its caller and existing result/report keys. No new CLI argument, source file, module, dependency or generic framework.

Securely create the exclusive no-follow lease before spawning, so a conflicting/unwritable lease refuses without an orphan. After direct Popen returns, persist its actual PID plus requested executable/argv hash/cwd, launch UID and requested new-session group BEFORE ps/getpgid or another fallible observer. Requested group is never observed identity. Flush the primary record before observing. Do not dump the environment.

Do not block SIGTERM across Popen and leak that added mask to the child. A narrow parent handler may defer raising during the spawn-to-primary-receipt phase, then honor the pending interruption at the first safe boundary. Preserve and restore the original handler/mask on every exit. If the caller already blocks SIGTERM, refuse before Popen with ValueError("compatibility supervisor requires SIGTERM unblocked"), preserving that original mask. This explicit configuration refusal does not pretend the child is normally terminable. Do not use a thread-unsafe preexec callback merely to hide the leak.

Qualify actual PID/PPID/UID/PGID/start from the direct child, using the existing pinned ps and optional actual getpgid with truthful fast-exit handling. Before any nonzero signal, recheck the exact qualified identity and that the original Popen child has not already been reaped. Send only TERM to that proved owned group. Perform an actual bounded wait, at most20seconds grace. No KILL. A normal already-waited child receives no nonzero signal. A vanished leader with surviving/unproved group members cannot authorize a guessed group cleanup.

Every launched child reaches an actual finally-wait attempt, including observer, persistence, interrupt and timeout failures. Use monotonic remaining time for the original timeout, keeping cleanup grace separate and explicit. Preserve the first error object, record later cleanup errors without replacing it, and retain an unsafe/unreleased lease for unknown identity, missing wait or surviving group. Do not report leaseReleaseSafe from a wrapper exit. Keep exit_code, timed_out and cleanup fields distinguishable from semantic acceptance.

## Consumer map

| Rule | Actual consumer | Boundary |
|---|---|---|
| Case supervision | scripts/sprint_workflow.py::compatibility_execute at4890 | Existing exact specimen/config/source/install guards and case classification stay unchanged. No acceptance from cleanup alone. |
| Policy controls | scripts/test_sprint_workflow.py::CompatibilityReportTests, timeout at13619 and exact-corpus/tamper tests | Existing256test methods remain, new bounded subcases use fake process faults and real owned success/timeout children. |
| Report adoption | Existing compatibility report validation and cmd_compatibility_execute | Unsafe/unreleased execution remains failed, native qualification and summary percentages unchanged. |
| Final CI | Existing owner compatibility route | No hosted execution is authorized. Final Q36single push and dispatch owner_compatibility=false remain binding. |

## Behavior contracts and evidence

| Input/state | Required behavior | Discriminator |
|---|---|---|
| Popen succeeds, first observer fails | Primary PID receipt already exists. First observer error preserved. Actual wait attempted. No signal without fresh proof. | Existing controlled probe plus new lease-at-observer subcase. |
| Normal successful or failing child already waited | Preserve actual exit, no TERM/KILL request, truthful group absence/cleanup state. | Real quick child plus fake PID-reuse/mismatch checks. |
| Timeout, real normally terminable child | Actual child mask is not newly blocked, qualified TERM only, actual wait and group absence. | Child mask/sentinel and existing timeout control. |
| Mismatched UID/PGID/start or missing ps | No nonzero signal, explicit unknown/retained state if not actually reaped/gone. | Mock each mismatch without touching another real process. |
| TERM ignored or wait unavailable | No KILL and no fabricated wait/lease release. Retain incomplete cleanup. | Controlled fake process only, no deliberately leaked live test child. |
| Persistence/interrupt failure | Original error wins, launch facts retained where writable, no untracked child or masked signal state claimed safe. | Secure prelaunch lease conflict and post-Popen failure subcases. |

## Dependency readiness

No feature dependency or product Source provider. Current code and policy tests are the Base. The reviewed workflow-only implementation is locally ready for integration. The full pinned suite actually passes256tests/2skips with necessary process and read-only network access. The earlier seven sandbox ps/DNS errors are preserved as failed setup. That passing suite does not cover this newly observed invariant.

## Acceptance criteria

| ID | Required observation | Local evidence | Final debt |
|---|---|---|---|
| A1 | Actual primary PID/argv/cwd launch receipt precedes every fallible observer. Exclusive lease failure before spawn launches nothing. | Mock observer-at-entry and persistence controls, actual receipt. | Integrated policy. |
| A2 | Original signal state restored, no supervisor-added blocked TERM in the child, pending parent interruption handled safely. | Actual controlled child mask/sentinel and bounded mock interruption cases. | Integrated policy on supported POSIX host. |
| A3 | Only fresh exact owned identity permits TERM. Completed/reused/mismatched/unobserved PID receives no nonzero signal. No KILL. | Semantic signal-request assertions, real owned timeout. | No general Windows/process sandbox claim. |
| A4 | Every spawned child has actual finally wait or explicit unresolved state. No false groupGone/leaderReaped/leaseReleaseSafe. | Success/error/timeout/wait/descendant-unknown cases. | Final caller acceptance remains separate. |
| A5 | Earliest error, actual child exit, source/install/tamper guards and report schema/percentages remain exact. | Existing exact-corpus/tamper tests and complete pinned policy suite. | Full integrated verification. |
| A6 | No unrelated group, environment exposure, new route or remote acceptance.256methods/2skips retained. | Mock wrong-identity cases, bounded logs, source diff and full policy. | Original CI/Word/binding/SemVer/F286/hash49 gates unchanged. |

## Test matrix

| Case | Combined states | Rejects |
|---|---|---|
| P1 | Real current function, fake Popen, denied observer, lease read before observer | Late or missing PID record and unqualified cleanup. |
| P2 | Actual successful/failed quick child and post-wait mock group reuse | Signalling after the original child is reaped. |
| P3 | Actual timeout child with mask/sentinel | Inherited added TERM block, KILL fallback, guessed exit. |
| P4 | UID/PGID/start mismatch and unavailable identity | Requested PGID treated as authority. |
| P5 | Wait error, ignored TERM, unknown descendants under fake process | False release or force escalation. |
| P6 | Lease collision, post-Popen persistence and deferred interruption | Orphan interval, overwritten error or leaked caller signal state. |

## Rejected alternatives

- Keep KILL as a fallback. It violates the selected TERM-only ownership contract.
- Infer group ownership from Popen's requested session id. Actual current identity is required.
- Mask TERM in the parent across spawn or use an unsafe preexec callback. Preserve the child signal contract without a leaked mask.
- Skip the observer or timeout tests in the policy gate. Keep the exact mandated full suite.

## Test plan

The one gate is regression. Extend existing CompatibilityReportTests methods with bounded subcases rather than changing256method count. Base RED must demonstrate a real invariant assertion against current code using safe mocked processes/signals. Fixed GREEN includes actual controlled owned success/timeout children, actual wait/receipt/mask assertions and no real unrelated signal. Preserve the old whole-corpus/source/input/install/copied-body tamper controls. Mock outcomes are labelled and never native acceptance.

Local: pinned UV Python3.12.13 -m unittest scripts.test_sprint_workflow with required process and read-only published-crate access, expecting256tests/2skips. Prose, adapter drift and scoped workflow/handoff checks follow the normal lifecycle. No Cargo, Docker or package publication is needed. Test data is generated in owned temporary directories, no tracked binary fixture. Genuine compiled child/process outcomes and mocked control-flow assertions remain separate.

Final: /verify --full includes the same policy gate at the integrated source. No extra hosted dispatch, new owner compatibility run, main merge or tag. Full sprint acceptance remains pending.

## HLD impact

- docs/hld/15-build-and-toolchain.md, CI job matrix finite process execution. Describe primary receipt, signal-mask preservation, qualified TERM20, actual waits and retained incomplete cleanup.
- docs/hld/14-development-backlog.md, F373 registration and exact unchanged scope/gate.

No WORKFLOW/command/skill rule changes are planned. If implementation needs one, revise this list and regenerate adapters before verification.

## Risk routing

Shared semantic behavior with multiple consumers and completion/evidence adoption: read current workflow/verify provenance, preserve exact caller/report rejection and run complete policy. Performance rider not earned, no timing claim. No parser, namespace, crate/binding/public API, font/layout or release change. New helpers, if necessary, must own concrete parsing/qualification work rather than only forward.

## Hash harness

Expected unchanged. No product/render/sample or immutable49baseline edit. Actual final harness remains due and is never re-recorded.

## Implementation checklist

- [x] Different-author contract assessment, approve only after semantic closure, then formal claim.
- [x] Preserve current safe mock-probe evidence and actual Base assertion RED.
- [x] Repair only existing process helper/control tests, preserve caller/report/source contracts.
- [x] Actual fixed process and mock fault GREEN, full256/2skip policy, strict scoped metadata checks.
- [x] Update HLD15 intent before freeze and independent implementation passes until0D0S0N.
- [ ] Prepare/integrate through normal workflow, final acceptance explicitly pending.

## Open questions

| ID | Decision | Status/source |
|---|---|---|
| Q-F373-1 | Primary lease before observers, no leaked TERM mask, fresh ownership TERM20 only and explicit unresolved waits. | INT recommendation adopted under Q107/all-findings ruling. |
| Q-F373-2 | Preserve existing256test methods with real controlled-child and safe mock subcases, no policy skip or new remote run. | Same standing ruling. |

No user choice is pending. Independent contract assessment, implementation and scoped local evidence have passed. Final integrated acceptance remains pending.

## INT contract adoption

Approved2026-11-16 under the standing user recommendation ruling after actual independent contract pass1, reviewer /root/contract_360_fresh, report5c05181f2bd22c74cea119424a6cf04c3861e7d9ba4410ce80ba70d4e210e8d4,0defects/0smells/0nitpicks. Root fully read all four shared-wave reports and independently reauthenticated all120996 frozen files/43048064148 bytes plus exact report hashes at c9486fd1. The review freeze ended before this adoption. Approval selects the contract, not completed implementation. Formal claim, actual Base RED/fixed GREEN, full policy and implementation microscope remain required.

## F373 microscope remediation, Q-S961-INT-108 and Q-S961-INT-109

Both newly registered S96.1 finding stories route to the existing running F-X373, which already owns the signal, first-error and timeout contract. No new F-ID or dependency cycle is introduced. D1 requires honoring a parent TERM captured during final persistence after the old last pending check. D2 requires distinguishing an identity-observer TimeoutExpired from the actual case-wait timeout. Adopt both independent recommendations under the standing user ruling, without changing256test methods/2skips or the result/report schema. Safe actual regression RED on Source95319, fixed GREEN and affected full policy are required. Independent implementation pass2 must reach0defects/0smells/0nitpicks before prepare. Microscope1reporta4a3531d is preserved unchanged and its proposed reproducers are still unexecuted at registration. Fullpolicy2PASS does not qualify these uncovered paths.

## Local readiness after machine restart

The actual independent implementation microscope2 reports0defects/0smells/0nitpicks on helper4c2abde2, tests1510e55e and HLD15bfecbbed. Both D1/D2 are closed. These exact reviewed bytes survived the machine restart. The historical reports remain unchanged. Old raw temporary logs were erased, so fresh evidence is retained in .claude/scratch/F-X373-restart-1 rather than claimed recovered.

Fresh authenticated Base90de54ac yields the intended missing-primary assertion RED. The exact full reviewed-before-fix helper95319b29 was reconstructed separately and authenticated before its safe D1/D2 RED, one method with two independent failures. Fixed focused GREEN passes one method. Fresh full policy passes256tests with2skips in116.808seconds, actual exit0, with exact six-file byte/size/mode/mtime pre/post guards. Real owned child success exits0 without signals. Real timeout exits23 through its TERM sentinel with unblocked TERM, actual wait, group absence and safe cleanup. Mock identity/fault controls remain distinct. Exactly255other test bodies are unchanged.

HLD15 contains the reviewed mechanism. HLD14 registration was present at worker Base, and Root's canonical a8f967e4 contains Q108/Q109 clarification. Integration preserves that canonical registration rather than replacing it with the worker copy. No product or baseline change. /verify --scoped F-X373 consumes this fresh local evidence and cheap checks.

Prepare only the sprint-final-acceptance checkpoint. Keep this plan approved. Integrated policy, /verify --full, Word, installed bindings, hosted CI, three-host SemVer union, F286 final native/Python/RSS/timing and immutable49hash harness remain pending. This local readiness does not supply final sprint acceptance.
