# F-X373 contract pass 1

**Verdict**: 0 defects, 0 smells, 0 nitpicks in the process-supervisor draft. This is an independent contract assessment, not implementation approval, a runtime qualification, genuine LOCAL or final completion.

## Independence and authenticated scope

Reviewer is /root/contract_360_fresh. I did not author Root's F373 plan, Q107 probe, current compatibility_process implementation or its policy tests. My F353 prototype/supervision work and prior independent reviews are disclosed. They are not evidence that this separate helper has already been repaired.

Read repository AGENTS/CLAUDE, winning WORKFLOW, generated adapters and canonical design/microscope/verify guidance, the complete F373 draft, HLD15 finite compatibility execution, Q107 HANDOVER before its observations, actual helper, caller/report validation and existing policy controls. This pass is distinct from the separately written F348 assessment.

Canonical input is `c9486fd12abefae50f83c7842b2b8ebb4c6893c6`. Plan SHA is `7adaddf0dab622a737d705906eba3e7cdd790fe169d54b6bb1dc847a47e4cf8d`. Current scripts/sprint_workflow.py SHA is `90de54ac6e1de30793b630f3f19a8caefdc999a2b7def22b202552e977d246d4`. Current test file SHA is `2d9e09a87f36fdd1002ccde1695ef303878d971ca1a6a5b7839cc812ca668fb9`.

Shared INPUTS `/private/tmp/s961-next-wave-contract-review-input1/INPUTS.json` SHA is `67a1eb79fd1644c46ac72a50eb7b3d0302f47b2afb9fcf3921a30fcb2e950a31`. Independent 8 MiB streaming authentication before and after both assigned design traces matched all120996 listed files and43048064148 bytes, with zero missing files or mismatches. INPUTS itself matched. Mutual report exceptions and excluded private357 remain explicit. Historical F353 pin mappings neither approve a provider nor authorize evidence rewriting.

No Source, Cargo, process/probe execution, signal, replay, formatter, target mutation, approval, state or other file write occurred in this pass. Only this report is written.

## Findings

### Defects: 0

No new contract defect identified. The three registered Q107 behaviors are explicitly owned repair targets, not newly counted audit findings.

### Smells: 0

No new structural smell identified. The plan keeps the concrete existing helper/callers and requires any extracted helper to own actual qualification/parsing work.

### Nitpicks: 0

No nitpick identified.

## Current evidence and proposed repair

The Q107 evidence is accurately bounded. `/private/tmp/s961-process-supervisor-q107-observation1/HANDOVER.md:3` identifies real current-function execution with mocked Popen/ps/killpg/waits, no real child or signal. OBSERVATION records absent lease at the first observer and TERM/KILL requests without qualified identity, including the second request after a fake completed wait. SIGNAL-MASK-OBSERVATION samples the actual calling-thread mask at the mocked spawn boundary. It does not observe a real child's inherited mask or a real wrong-target event. The plan preserves those limits at `.claude/plans/F-X373-design.md:9`.

The source matches that trace. `scripts/sprint_workflow.py:4679` adds SIGTERM to the mask around Popen. The first fallible ps runs before the exclusive lease is created at `scripts/sprint_workflow.py:4683`. Cleanup at `scripts/sprint_workflow.py:4699` iterates TERM/KILL without qualified ownership and without first excluding an already-waited child. Original-handler restoration is outside some fallible setup/cleanup operations. These are existing registered Q107 causes. Their actual repair and regression evidence are still due.

The proposed prelaunch exclusive no-follow lease eliminates the lease-collision orphan interval. The post-Popen primary PID/argv/cwd/UID/requested-session record must be flushed before ps/getpgid, with requested PGID explicitly not authority (`.claude/plans/F-X373-design.md:23`). Post-Popen persistence failure still requires actual finally-wait and truthful retained unknown state, not a claimed durable PID record that could not be written. The first error object must remain primary while cleanup failures are additional evidence. The existing result keys and case-acceptance semantics remain separate.

Signal handling is concrete. The supervisor must not add a blocked TERM across spawn. A narrow deferring parent handler can cover spawn-to-primary-receipt without raising before the actual PID is retained, then honor a pending interruption at the safe boundary. Original handler/mask restoration applies to every exit, including prelaunch lease/log failures and cleanup errors. An already-blocked caller TERM is an explicit pre-Popen configuration refusal with exact ValueError text, not a silent mask change or a claim that the child is normally terminable (`.claude/plans/F-X373-design.md:25`). Actual controlled-child mask/sentinel and mock-interruption subcases are required before accepting this behavior. No thread-unsafe preexec callback or general Windows guarantee is selected.

The proposed signal gate combines actual PID/PPID/UID/PGID/start, fresh identity immediately before any nonzero signal and the original Popen child's unreaped status. The last condition matters because a stale PID/group observation cannot authorize signalling a reused identity after wait. A missing/vanished leader or mismatched identity does not grant a group kill. Only qualified TERM and at most20seconds of cleanup grace are allowed, with no KILL fallback (`.claude/plans/F-X373-design.md:27`). Ignored TERM and unknown descendants are safe mock cases, not deliberately leaked live tests. Unknown or incomplete cleanup must retain an unreleased lease even when a wrapper exits successfully.

Finally-wait is required after every successful launch, including observer, persistence, interruption and timeout errors. Monotonic remaining original timeout and separate cleanup grace prevent resetting the wait budget after observation. The actual waited exit, timeout classification and cleanup errors must stay distinguishable. A timeout result remains distinct from an ordinary assertion failure or a raised observer/persistence error, preserving the existing caller/report contract (`.claude/plans/F-X373-design.md:29`). No current source implementation is being claimed to satisfy this yet.

## Caller, report and test closure

The named caller at `scripts/sprint_workflow.py:4890` embeds exit_code/timed_out/cleanup in the actual attempt record and rejects unsafe cleanup. Its outer failure receipt retains actual attempted counts and original error. Report adoption additionally requires groupGone, leaderReaped and leaseReleaseSafe, and the named non-success route requires no signals at `scripts/sprint_workflow.py:4999`. Thus a safe wrapper exit cannot establish semantic compatibility. The draft preserves these keys and separates native qualification, source/install/tamper guards, percentages and cleanup. It authorizes no hosted dispatch or new acceptance route.

The test plan names reachable discriminators. The existing timeout test at `scripts/test_sprint_workflow.py:13619` launches an actual owned normally terminable child. New subcases can challenge mask/TERM/wait behavior there without signalling another real process. Safe fake-Popen cases can assert primary-record ordering at observer entry, post-wait reuse rejection, UID/PGID/start mismatch, ignored TERM, persistence faults and first-error preservation. Conflicting leases must launch no child. Actual success/timeout/mask receipts and mocked signal requests remain separately attributed. The exact implementation and all new outcomes are UNEXECUTED in this review.

A static Python AST count found256 test_ methods in the existing test classes, without importing or executing the test module. The two existing conditional published-family skips at `scripts/test_sprint_workflow.py:6771` and `scripts/test_sprint_workflow.py:6917` remain explicit. Extending existing methods with subcases can retain256methods/2skips as required. The documented full policy run uses pinned UV Python3.12.13 with necessary process/read-only published-crate access, not a sandbox failure relabelled GREEN. This review did not run it or independently claim a new256/2pass.

## Remaining obligations and handback

Actual safe Base invariant RED, fixed real-child and mock fault GREEN, exact original first errors/report schema, complete256/2policy, earned scoped prose/adapters/workflow checks, HLD15 intent and an independent implementation microscope remain required. No process-group cleanup algorithm is proved by design inspection. First-error, persistence, deferred-interruption and unknown-descendant paths need their named actual tests.

There is no product/XML/binding API, quota, Source/Field authority, sample or baseline change. Full integrated verification, original CI/Q36 routing and all Word/binding/SemVer/F286/hash49 final obligations remain pending. The report makes no wrong-target incident, child-inheritance runtime, environmental OOM, hosted compatibility or final acceptance claim.

The pass ends after this report. All F373 reviewer ownership is returned to INT. Only the two explicitly assigned reports were written across the two distinct reviews. The shared freeze remains under INT until all four reports are read and the frozen pins reauthenticated.
