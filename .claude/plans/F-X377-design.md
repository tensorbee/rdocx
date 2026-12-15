# F-X377, Qualify read-only process snapshots without setuid ownership assumptions

**Status**: completed
**Sprint**: S96.2
**Size**: S
**Depends on**: none
**Test gate**: regression

## Problem

The two frozen restart controllers send a final read-only `/bin/ps` absence query through `compatibility_process`. Their call sites are `.claude/scratch/S96.1-restart-20261116-1/F362-controller-restart1/controller.py:323` and `F353-E2E3-controller-restart1/controller.py:340` under the same parent directory. The helper requires observed effective UID to equal launcher real UID at `scripts/sprint_workflow.py:4729`. That is the correct guard for workload signal authority. It is the wrong protocol selection for a setuid read-only observer.

Both frozen observer leases record actual wait, exit1, leader reaped and group gone, but `leaseReleaseSafe` false and no signals. Their results retain collection false. They do not retain the tuple rejected by the ownership guard. A later separate read-only observation records launcher real/effective UID501 and the spawned ps self-row effective0/real501, actual wait0 and no signals. This is evidence of the later observation, not the missing earlier tuples or a proved race. The backlog records `/bin/ps` as root-owned setuid. This draft does not independently execute or stat it and does not infer the exact original failure tuple from that registration.

## Spec reference

- `docs/hld/14-development-backlog.md:10148`, F-X377, Q-S961-INT-113.
- `docs/hld/15-build-and-toolchain.md:1217`, finite process supervision, primary receipt, fresh owned TERM and actual finally wait.
- `.claude/WORKFLOW.md`, Acceptance contracts and composition checks and atomic feature rhythm.
- `.claude/commands/verify.md:40`, Build, artifact and semantic outcome, separate wrapper, child and semantic outcomes and retained failures.
- `.claude/skills/differential-testing.md`, Composition and discriminating fixtures. This is internal protocol regression, not external product parity.

## Approach

Choose canonical guidance and an executable controller-local adapter example in the existing `.claude/commands/verify.md`, with no new shipping script, module or API. Extend the existing `test_actual_case_timeout_reaps_its_owned_process_group` method in `scripts/test_sprint_workflow.py:13619` with subtests that extract and execute that exact marked Python example under controlled providers. Do not create another test method. Regenerate the existing verify skill adapter after the command changes. Document the distinction in the existing finite-process section of HLD15. Do not change `scripts/sprint_workflow.py`, its compatibility function, its ownership checks or historical helper copies.

The selected example has the controller-local signature `readonly_process_snapshot(output_dir: Path, label: str, live_observers: dict[int, subprocess.Popen]) -> dict`. It is not an importable workflow or product API. Its only supported production platform is the current Darwin controller host. `output_dir` is a predeclared absolute private evidence directory within the controller's approved ignored runtime root. `label` must be a predeclared simple basename. `live_observers` is the calling controller's retained observer-only registry, not a workload registry or signal lease. It retains actual Popen objects until successfully waited. No caller-supplied executable, argv, environment, PID selection or command string is accepted. Each new controller copies the reviewed example literally, pins it and is independently assessed before execution. Frozen controllers remain unchanged.

The fixed argv is exactly `['/bin/ps', '-axo', 'pid=,ppid=,uid=,ruid=,pgid=,lstart=']`, without a shell. An all-process numeric snapshot avoids the ambiguity of exit1 for an empty `ps -p` selection and exposes no command arguments or environment. The only environment is `{'PATH': '/usr/bin:/bin', 'LC_ALL': 'C', 'LANG': 'C', 'TZ': 'UTC'}`. The cwd is the canonical repository root resolved and pinned before execution. The controller request binds that exact absolute path, argv, example hash, real/effective launcher UID, executable resolved path, stat mode/owner/size and SHA256. These executable facts are informational admission pins, never signal authority. Any inability to obtain the prescribed pins fails before launch. Darwin applicability and fixed inputs are checked before launch, not guessed from another host's ps syntax.

### Launch, receipt and actual wait

1. Inspect and retain the original parent signal mask and TERM handler before Popen. Refuse a caller with TERM already blocked before launch. Enter the actual try/finally scope that owns every returned child and performs finally wait and signal restoration before any launch. Within that scope, open an exclusive no-follow0600 receipt descriptor and separate exclusive no-follow0600 stdout/stderr descriptors, then persist requested inputs with phase `not-started`. Use the existing full-write/fsync discipline. Existing path, symlink, failed write or failed output open refuses before launch. Do not truncate an older receipt or retry with another name.
2. Still before Popen, install the parent TERM handler with launch deferral already active. While active, the handler only records a pending stop and cannot raise or invoke the prior handler. Do not block TERM in the parent across Popen and do not add TERM to the child's inherited mask. Launch one `subprocess.Popen` with fixed argv/cwd/env, stdout/stderr descriptors, `shell=False` and `start_new_session=True`, inside that same try/finally. A stop captured during Popen return must remain deferred until the actual returned child is assigned to the local variable, its actual PID is retained, and its Popen object is retained in caller-owned live_observers. A returned child is never replaced by requested or inferred launch facts. Do not route this child through compatibility_process.
3. While launch deferral remains active, immediately populate and persist the actual PID and requested session/PGID launch receipt before any postlaunch parsing, file hashing, process query or semantic evaluation. A requested PGID is not an observed identity. Record a persistence exception as the primary error before draining a pending stop. Only after actual child retention and this persistence attempt may deferral end and the pending stop become an interruption routed through finally wait. If persistence failed first, that exact error stays primary and the stop is supplemental evidence. If persistence succeeded and a stop is pending, interruption is primary. Restore the original handler and mask on every path, and honor a late stop captured during final persistence, close or restoration. No stop boundary can bypass the enclosing finally wait or grant observer signal authority.
4. Perform one checked `child.wait` against a5second monotonic child deadline measured immediately before Popen. In finally, if no successful wait has occurred, perform one further actual wait with at most20seconds. This is an observer wait allowance, not a TERM grace or workload expected-timeout classification. Never call terminate, kill, os.kill, killpg, subprocess.run or a timeout helper that implicitly kills. Never signal the observer or its group, including signal0 as an ownership shortcut.
5. Preserve the exact first exception object in-process and its bounded type/message in the receipt. Keep later persistence, wait, close and restoration failures in ordered supplemental errors. On receipt persistence failure after launch, retain the in-memory actual PID and finally wait, then attempt an independent failure receipt under a predeclared exclusive fallback basename. If both persistence paths fail, report that durability failure to the caller and retain unsafe state. Never claim a primary receipt was durable when its write failed.
6. Persist actual exit code, successful-wait flag, timeout boundary, stdout/stderr hashes and byte lengths, signal list always empty and final disposition. Child exit0 alone is not observation success. Exit nonzero, timeout, output/read/parse error, captured stop or any required receipt failure fails the observation. An unreaped child retains its actual PID/object in live_observers while the controller is alive and unresolved observation state. Remove its object only after an actual successful wait, including when a separate error remains primary. A raised adapter exception must not drop the sole reference to an unwaited observer. No automatic retry or broad process search for a replacement identity follows.

The observer is in a separate session. An enclosing controller's qualified workload-group cleanup must not include or adopt that observer session. The adapter grants no signal authority to the outer supervisor, caller, later cleanup or recorded numeric rows. If the observer exceeds both waits, the bounded adapter fails with unresolved state. It cannot promise forced termination. Root must resolve it by fresh read-only evidence and actual wait where possible. No group-gone, idle, lock release or cleanup-safe conclusion follows from a timeout or an unavailable query. A future controller requires at least25seconds plus its reviewed receipt/guard margin for this observer, separate from every workload bound. Do not run an observer if the enclosing deadline cannot accommodate that window. No finite bound on a hung filesystem fsync is claimed.

### Snapshot records and interpretation

If no actual successful wait occurred, do not parse or seal mutable output as final evidence. Record unresolved state and retain the live observer. After actual wait and final output close, read at most8MiB stdout and64KiB stderr for interpretation, require the stored file sizes not exceed those caps, retain the original files privately and reject oversized output without truncating it into a valid snapshot. Allow at most32768 rows. Do not stream an unbounded PIPE into Python memory. Raw files can exceed the interpretation caps before exit, which is an observation failure, not an output-size guarantee for a stuck tool. This fixed local tool is not a general untrusted command runner.

With LC_ALL=C and TZ=UTC, each nonempty stdout line must contain exactly five decimal identifiers followed by the five `lstart` fields. PID must be positive, PPID/UID/RUID/PGID nonnegative, start must parse as the complete C-locale ps date. Reject malformed lines, duplicate PID rows and unexpected nonempty stderr. Preserve each original line and its parsed values. Do not normalize effective UID into real UID or require effective UID to equal launcher UID. A self-row matching the actual child PID may disclose its UID/RUID, PPID and PGID. Preserve an absent self-row as `self_row_unavailable`, not an invented same-UID tuple. No row is a signal lease or evidence of immutable identity after the snapshot.

The structured receipt distinguishes `launch_recorded`, `actually_waited`, `actual_exit`, `output_valid`, `observation_success`, `observer_reaped` and `unresolved`. It contains `authority: 'read-only'` and `signals: []`, with no `process_identity` or `leaseReleaseSafe` key that could be mistaken for workload authority. `observation_success` requires durable required receipts, actual wait, exit0, valid complete bounded output and no primary or supplemental failure. Missing self-row is explicitly unknown and does not alone invalidate an otherwise valid all-process snapshot. The actual positive privilege observation required by A377-3 must include the self-row.

For final workload absence, the consumer takes the finite actual workload PID/PGID set from already authenticated primary receipts, never from user input or inferred command addresses. It checks both PID and PGID membership in the valid snapshot. A matching or reused PID/group conservatively means absence is not proved. Absence establishes only that snapshot-time observation. It does not prove target idleness, file-lock absence, descendant termination, lifecycle identity, previous successful waits or source/output validity. Those retain their existing separate positive proofs. The observer's own PID is not appended to the workload primary roster or workload attempt count. Observe it separately.

## Consumer map

| Rule | Entry points and outputs | Shared provider and caller policy | Lifecycle stages compared |
|---|---|---|---|
| Workload ownership | Unchanged compatibility_process and its existing callers | Exact UID/PID/PPID/PGID/start and fresh TERM20, no KILL | Launch, receipt, observe, wait, fresh cleanup, restore |
| Read-only snapshot | Canonical verify example copied into a new reviewed controller | Fixed argv/cwd/minimal env, actual Popen receipt, no signal API | Preflight, launch, first persist, checked/finally wait, output parse, final persist |
| Final primary absence | New controller's finite authenticated primary set and snapshot rows | No command matching, replacement PID or retrospective authority | After all original workload waits and guards, then independent idle/lock proof |
| Regression | Existing policy test method with extracted canonical example | Controlled subprocess/filesystem faults, no arbitrary live process killing | Every receipt/wait/error/restoration boundary |
| Historical evidence | Frozen F353/F362 controllers, leases and results | Read-only identities remain pinned and failed | No rewriting, repinning or retroactive collection success |

## Behavior contracts and evidence

| Surface | Exact current fact or proposed choice | Identity and citation | Discriminator or remaining evidence |
|---|---|---|---|
| Ownership guard | Existing effective-UID mismatch refuses ownership | scripts/sprint_workflow.py:4714 to4730, SHA4c2abde20ad682f71e0cace3062b99db1d5ac64e8caa0489bc040d1a768e5e7a | Existing UID control stays refusing, guard/helper byte exact |
| Original F353 observer | Waited, exit1, group gone, reaped, unsafe, signals empty, no rejected tuple | Frozen final-primary-absence-observer.combined.lease.json:7 under F353-E2E3-runtime-restart1, SHA9774ef4a76249c0d82e274cf00f000efbcebe27ef2d748889e4476b754e3e289 | Historical only, no causal tuple reconstruction |
| Original F362 observer | Same failed observer disposition | Same basename under F362-runtime-restart1:7, SHA03ebaca48fda3219a6cd78d8c2517c9807205e5422dc882d00ac22cb07d60c36 | Historical only, collection false remains |
| Later actual ps observation | Launcher UID/EUID501, self EUID0/RUID501, wait0, no signals | PS-SELF-UID-OBSERVATION.json:1, SHAb4e02f9c262f459e9967242bf67e135de0ca8c760a15fd838b95a6ed7530ab40 | Actual later read-only fact, not repaired protocol or workload authority |
| Proposed fixed adapter |5second first wait plus20second finally allowance, no signals, bounded parse | Q-S961-INT-113 recommendation in this draft | Controlled faults and one actual new source-bound observer still due |
| Policy size | Extend existing methods, retain256tests/2skips | scripts/test_sprint_workflow.py SHA1510e55e11993dba8c8f9a575d8ec2d0ef2cdab3580053b0c41b5cfc97689519 | Actual later policy suite must confirm count and skips |

All evidence basenames in this table are under `.claude/scratch/S96.1-restart-20261116-1/`. Current helper and both frozen helper copies have the identical4c2abde2 SHA above. F353 RESULT.json SHA55100ccfdd476f7b7c925020babcba001af0d97795bc527063c1d869e66b9a49 records12 primary attempts and collection false. F362 RESULT.json SHA78243d305515a118a45e5aa0d3a92382159cd107d76a64684982df9c027dd665 records36 and collection false. This design does not run or qualify any product assertion.

## Dependency readiness

Draft input Base is `81c5d8910641f781cdae75cf9bd87152b3cc7a1e`. Registration metadata was being finalized by Root during this read. The final read showed the canonical branch with only this draft and the unrelated independent F362 review untracked. Input identities read for this design are:

- `docs/hld/14-development-backlog.md`: SHA256 `54005a0108f0335e539a457bd0cbb1fb57f251077df35f5af2dab46e391cdaaf`.
- `docs/sprints/CURRENT_SPRINT.md`: SHA256 `0f8705af3fdc640e08b5d02c93574611e7b9a93651983d8c6413872e72da98df`.
- `docs/sprints/BACKLOG.md`: SHA256 `89201338c5ed21376ca1698fb0151b79f1bd88df92eef093ba5964a046cff783`.
- `.claude/commands/verify.md`: SHA256 `2a35af6c71592903c62d0dcc692482b110e17ba2ef03fa802518b7494503a104`.
- `.claude/WORKFLOW.md`: SHA256 `cd3a3880c3e300ce6dd7bc9a1c6bb700e60687b9c931e42bd7972690e3f93fac`.
- `docs/hld/15-build-and-toolchain.md`: SHA256 `bfecbbed3f0818bf521fa14368b22525249d8da4265d5a499deada4ea0f15780`.
- `.agents/skills/design/SKILL.md`: SHA256 `effab39de8498e23eef96ce31de80e16725d86f07804d75d99294a5e1a4e0f25`.
- `.agents/skills/risk-routing/SKILL.md`: SHA256 `3817f15fc55aa3f0e3bfc83524361dbb180ce895c654295a88afc12abdc4ed43`.

These are factual design pins, not a frozen execution grant. Reauthenticate or disclose any later metadata-only drift before implementation. The generated design and risk adapters match the canonical source hashes printed in them. No source/configuration or frozen historical evidence was written.

F377 has no formal dependency. CURRENT_SPRINT and BACKLOG both say pending, with no claimed owner. This draft is not implementation authorization or approval. Root's current policy execution session89415 owns its execution window and must finish before any later local checks. No policy, probe or Cargo execution occurred during drafting. No progress record existed for F377 at drafting time.

This author writes only this sole plan. Root retains shared registration and status work. Subsequent implementation must acknowledge the reviewed plan, recheck current command/test/source pins and preserve every frozen evidence file. New F353/F362 controller adoption waits for their own explicit review and lease. It does not require rerunning either old batch to demonstrate this observer fix and cannot discharge their outstanding product predicates.

## Acceptance criteria

| ID | Input/setup | Expected observation or refusal | Consumers | Local test | Final gate |
|---|---|---|---|---|---|
| A377-1 | Fixed example, completed controlled child, differing EUID/RUID self-row | Exact actual PID receipt precedes postlaunch fallible work. Wait and valid rows succeed, differing privilege is disclosed without signal authority | Adapter and final absence consumer | Existing process-test method, read-only subtests | Canonical guidance/adapter review |
| A377-2 | Launch, initial/primary/final persist, output close/read/parse, first wait, finally wait and late TERM faults | Actual launched child always reaches finally wait. Exact first error preserved, ordered supplemental errors, signal state restored, unresolved and failed durability never success | Adapter | Existing process-test method, bounded fault table | Current policy256/2 plus independent implementation microscope |
| A377-3 | One actual fixed-argv observer on pinned Darwin executable and source | Retained primary receipt, stdout/stderr, actual wait/exit and self UID/RUID distinction. No signal requests, no product result inferred | Current real controller-local example | One approved actual read-only run, after controlled cases | Source-bound actual receipt and independent authentication |
| A377-4 | Existing workload UID/PPID/PGID/start mismatch, reused/waited child, ignored TERM and observer errors | Existing guard remains exact. No new authority, no KILL, no signal to reaped/unproved group, actual owned TERM20 controls unchanged | compatibility_process | Existing process-test controls, byte/source restoration proof | Policy256tests/2skips unchanged |
| A377-5 | Empty selected primary set, absent finite IDs, present/reused PID/PGID, malformed/oversized output and missing self-row | Only valid snapshot absence is reported, reused/present means unproved. Unknown self fact disclosed. No lock/idle/group-cleanup conclusion or changed attempt denominator | Final absence consumer | Existing process-test subtests | New controller review before any future use |
| A377-6 | Frozen failures, command/test implementation and generated verify adapter | Old controllers, helper and failed leases/results byte exact. No new shipping module/API/file, no environment/command-argument dump, prose/drift clean | Workflow and evidence custody | Static diff and pin verification, same method collection | Scoped gate, independent0D0S0N, final verify union |
| A377-7 | Controlled pending-stop callbacks from Popen return and first actual launch persistence, with success and refusal variants | Prelaunch handler/mask/finally scope is active, safe child mask retained, actual returned child/PID registered before pending stop honor, persistence succeeds or its exact failure stays primary, actual finally wait and restoration occur with no signals | Adapter launch and interruption boundary | Existing process-test C5 subtests, Q-S961-INT-114 | Independent clean revised contract and implementation review, actual later local regression |

## Test matrix

| Case | Combined modes/state | Expected | Wrong implementation rejected |
|---|---|---|---|
| C1 | Controlled exit0, self EUID0/RUID501, launcher501, valid multiple rows | Valid read-only observation, both UIDs retained, no kill/killpg/terminate calls | Reusing workload UID guard, treating row as authority |
| C2 | Popen raises, prelaunch persistence/output failure | No phantom child/PID or wait success, no later spawn | Receipt invented before actual launch |
| C3 | Primary receipt fails after Popen, then child exits | Finally wait happens, fallback failure receipt records actual PID, original error stays primary | Fallible observer before receipt or dropped child |
| C4 | First wait timeout then finally success, both timeout, wait raises | Exact timeout/error retained, actual wait result distinct, never implicit termination | subprocess.run timeout, timeout labelled workload success |
| C5 | Installed handler invoked by controlled Popen provider immediately before it returns the actual child, and by first postlaunch persistence, each with successful persistence and with a persistence error. Also early/late stop and close/restoration faults | Handler is already deferring before Popen. Actual returned child/PID and live registry are retained before stop honor, launch receipt persists or records its exact failure, child reaches finally wait, signal list stays empty, handler/mask restore and first error wins | Handler installed after launch, stop raised before retaining returned child, persistence failure replaced by interruption, or lost late TERM |
| C6 | Malformed number/date, duplicate PID, oversize stdout/stderr, nonzero exit, unexpected stderr | Observation failure, original bytes retained privately | Partial/truncated output accepted as absence |
| C7 | Zero/one/many finite primary IDs, PID reuse or group member with another leader, missing self-row | Conservative absence check, self privilege unknown where absent | PID-only absence or unknown converted into same-UID fact |
| C8 | Existing uid/ppid/pgid/start/reaped/timeout controls plus observer adapter | Workload guard remains rejecting and signal policy unchanged | Global UID relaxation or signal authority propagated from snapshot |

No Rust/XML/API/layout axis is affected. No workload replay, broad performance campaign, external oracle or Cargo build is required for this protocol repair. Source/target idle and lock checks are excluded from snapshot semantics and remain mandatory in their original controllers.

## Rejected alternatives

- Relaxing compatibility_process UID checks would weaken workload signal ownership.
- Treating every read-only tool as an owned workload repeats the setuid error and adds irrelevant signal authority.
- subprocess.run or communicate timeout cleanup can kill implicitly and is not this no-signal protocol.
- PID kill0, broad group signals, command matching or guessed start values cannot confer ownership.
- A new shipping helper/module/file/API adds an unneeded runtime surface for two finite private controller consumers.
- Editing the frozen controllers or repinning failed leases would erase actual failed evidence.
- Counting a later ps self-row as an original tuple or fast-exit race would invent causality.

## Test plan

| Timing | Category | Exact test or check | Observation |
|---|---|---|---|
| implementation local | regression | Extend `test_actual_case_timeout_reaps_its_owned_process_group`, extract marked canonical example | A377-1/A377-2/A377-4/A377-5/A377-7, controlled actual function calls and real fault sensitivity |
| implementation local | regression | Existing method against Base guidance then selected implementation | Record actual missing/wrong-adapter RED and candidate GREEN. UID-guard rejection remains an expected correct control, not a product RED |
| implementation local | regression | One approved actual fixed-argv snapshot after controlled GREEN | A377-3, bounded private raw files, actual child receipt and waits |
| scoped | regression | Pinned Python3.12 `-m unittest scripts.test_sprint_workflow`, after session89415 and ownership return | Exactly256tests/2skips, no new skip or method, required existing controls retained |
| scoped | regression | prose_check, sync_agent_skills --check, diff and source/evidence pin audit | A377-6 and actual source restoration, independent clean review |
| final sprint | regression | `/verify --full` and sprint review union | Current metadata/policy/prose/adapter and all unrelated final debt retained |

**Test gate**: regression. Required actual observer and controlled failure/wait cases are conjuncts, not substituted by a static guide test. No checks have been executed in this design task. Do not overlap Root's policy run or imply that historical observation already passes this new adapter. Use real mutation or controlled wrong-behavior variants inside the existing method to show dropped finally wait, swallowed first error, UID coercion and accidental signal APIs are rejected. Restore all monkeypatches with context managers. Record unchanged scripts/sprint_workflow.py and frozen input hashes before and after checks. No source mutation of the workload helper is needed to get RED.

## HLD impact

- docs/hld/15-build-and-toolchain.md: finite process ownership, distinct read-only snapshot protocol and absence limits.

## Risk routing

- Shared semantic behavior with multiple consumers: `.claude/skills/differential-testing.md`, Composition and discriminating fixtures. Compare the two controller adoption points against one canonical example, controlled failure lifecycle and current actual observer. No external parity claim.
- Completion status, capability ownership or evidence adoption: `.claude/WORKFLOW.md`, Acceptance contracts and composition checks. Root reruns affected policy after actual metadata changes. Historical failures and current source applicability remain separate.
- No published API, parser/serializer, crate, dependency, shipping module, feature flag or product performance rider is earned. The existing generated verify adapter must be regenerated and drift-checked, not edited by hand. The required new plan is explicitly authorized.

## Hash harness

Expected unchanged. All49 entries remain fixed. No product code or output serializer changes. Final integrated harness remains due under normal sprint verification, with no per-story baseline recording or unnecessary Cargo execution.

## Implementation checklist

- [x] Root prospectively adopts Q-S961-INT-113 and same-owner D1 amendment Q-S961-INT-114 under the standing INT ruling. No plan approval or execution follows.
- [x] Independent revised contract pass2 reaches0defects/0smells/0nitpicks before approval.
- [x] Acknowledge current plan and pins, confirm policy execution ownership returned.
- [x] Add one marked controller-local example in existing verify command, extend the existing policy test method, update HLD15 and regenerate only the verify adapter.
- [x] Keep compatibility helper/guard and frozen controller/evidence identities exact.
- [x] Execute controlled regression and sensitivity, actual approved snapshot, source restoration and policy256/2.
- [x] Complete scoped checks and independent implementation microscope to0D0S0N.
- [x] Leave new controller adoption, product claims and all sprint final gates explicitly separate.

## Open questions

| ID | Affected F-IDs/A-IDs | Recommended decision | Status and source |
|---|---|---|---|
| Q-S961-INT-113 | F377 A377-1..6, future F353/F362 controller observations | Adopt this fixed Darwin read-only snapshot protocol in existing guidance with an executable controller-local example and existing test-method extension. Keep all workload UID/identity guards byte exact, prohibit all observer signals and implicit kill-on-timeout, retain actual receipts/waits and failures. No new shipping helper/API/file. No historical collection reclassification | Answered prospectively by Root on2026-11-16 under the standing INT ruling. Plan remains draft pending clean independent review. No execution credit |
| Q-S961-INT-114 | F377 A377-2/A377-7/C5, same-owner acceptance amendment for contract pass1 D1 | Make parent handler, original-mask checks and actual finally-wait scope active before Popen. Retain the actual returned child/PID before honoring pending stop, attempt launch persistence first and preserve its failure before interruption, keep child TERM unblocked. Add Popen-return and first-persistence callbacks. Preserve no-signal, actual-wait and first-error rules | Answered and adopted by Root on2026-11-16 under the standing INT ruling. Same F377 owner and acceptance amendment, no new product F-ID or cycle. Draft pending independent clean pass |

Contract closure is complete at draft level: fixed argv/cwd/env, function inputs/output distinctions, bounded parse, failure/interrupt/wait lifecycle, both controller consumers, no signal ownership, current source pins and actual versus historical facts are specified. API numeric conversions, XML placement and imported document states are inapplicable because no shipping document API or data model changes. Pending work is independent revised contract review and actual implementation evidence, not an unresolved claim that the old UID guard should change.

Revision2 incorporates only contract pass1 D1 and Root's prospective Q113/Q114 adoption. The exact initial plan SHA256 `420ce9e9e5a1563a1fef6e468ad26ec83b5b0495d11751ad80eeb13010d5e174` is preserved at `.claude/scratch/S96.1-restart-20261116-1/F377-design-pass1-before-D1/F-X377-design.md`. The independent report is `.claude/reviews/F-X377-contract-pass-1.md`,1defect/0smells/0nitpicks. This revision is remediation of that plan finding, not a new review verdict. No historical controller, evidence, workload helper, shared status or execution result changed. No policy or Cargo execution occurred.


## INT approval

Approved2026-11-16 after actual independent revised contract pass2 c36a1887e306f34bc0858cb44a1b5e919dacb372a417017f80e17448b3be0167,0defects/0smells/0nitpicks. Root fully read both reports and the revised launch protocol. Q113 and same-owner Q114 are adopted under the standing user ruling. Earlier draft statements describe their historical stage. Actual pinned helper4c and historical failed controllers remain unchanged. No claim, implementation, observer execution or provider acceptance follows approval. Controlled Base/fixed evidence, actual source-bound observer, unchanged256test/2skip policy, scoped checks and independent implementation review remain required. Other new intake designs continue separately.
