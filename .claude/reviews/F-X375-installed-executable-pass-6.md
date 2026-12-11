# F-X375, installed executable and full70 carrier, pass 6

**Reviewed**: Frozen Carrier4, all effective 161 variants, shared startup/instrumentation changes and whole production-source applicability to prior review. Twelve changed copied members have 798 added and 148 removed lines. Eight are carrier Python files. The 18 current carrier/Source3 Python files total 5560 lines.

**Verdict**: 1 defect, 0 smells, 0 nitpicks. D15 is closed in source. D16/Q192 survives for actual interruption behavior and instrumentation first-error ordering. No dynamic control, source adoption, build permission or feature completion is supplied.

## Scope and authentication

Read `/private/tmp/s961-f375-installed-full-controls4/HANDOVER.md` first, then the actual prior independent review, current SCOPE, derivation, source audit, complete row map, changed source and preservation records. Prior source assessment was reused only after exact correspondence checks. Canonical branch/status and sole-writer context are attributed to INT. No Git or process observation was performed.

The handover SHA-256 is `467e5973bd3f311248ff53f9e9071c94f31ab57ce481251778660875b24da35d`. The packet manifest is `c74cfaf9f7fd7a8cc0daac88aee152525c8e598510e27b9d18eb61ab46b3243d`. All 679 payload members and 11534773 bytes authenticate against exact membership, hash, length, full mode and nanosecond mtime, with zero mismatch.

All 324 complete predecessor before images, including the Carrier3 manifest and earlier custody, match their recorded bytes and metadata. Recorded physical before/after rows agree. This is documentary authentication, without a fresh original-process or access-time claim. All twelve full forward/inverse textual diffs match their actual before/after texts. No inverse or patch was executed.

All eight production Source3 modules, its identity and the ordinary helper remain exact. The current principal pins are:

| Input | SHA-256 |
|---|---|
| ROW-MAP | `bfc1b5ceba74ec6d7795850a9b930e4e8ca2f70c3e25d0dd0d3ae55de2cbb5db` |
| Source3 identity | `19d6b719b6522746d4a45a85a44db08e6da56d7f589efd5dbe986aa169bf0b97` |
| Production controller | `dfb9200e608c7d2606295d1f5fbdaaed6a1d03f81cc31fa1e070cd8126844fd7` |
| Ordinary helper | `4c2abde20ad682f71e0cace3062b99db1d5ac64e8caa0489bc040d1a768e5e7a` |
| Shared support | `2152977f543be759517e75c797c6c027065e4764166cd22bccb008f0c5de504e` |
| Helper edges | `82b68da520822884093d2d88b9c76e5602f6faa14ed7b55030fc081c4e69cbe7` |
| Wrapper edges | `d4815fa1b53c57b52db9ee66467bcd1cae05a18efcf22b026275c0296ee874f4` |
| Cases | `7d9753b38d6aeee33688a3e80881cbc9ed17a560869fbd9e821347ca7f7bbd0c` |

All original 70 IDs, literal inputs and literal expected observations remain. All 138 Carrier3 variants remain in order. The 23 added slots give 161 unique per-row variant calls, with actual effective names resolved through the worker registry. Two added calls use shared_entry_case and 21 use edge_observer_case. Every call remains UNEXECUTED and unadopted.

## Defects

### D16, instrumentation still changes real interruption and first-error outcomes

`/private/tmp/s961-f375-installed-full-controls4/support.py:144`

The new observer protection catches every BaseException raised by its callback, routes or retains it, and returns normally. This includes a real InterruptedError from the actual admitted helper handler, not only a persistence error. RemoteNotice directly delegates to that installed handler at `/private/tmp/s961-f375-installed-full-controls4/source3/protocol.py:391`. The immutable handler raises InterruptedError whenever defer_term is false at `/private/tmp/s961-f375-installed-full-controls4/helper/sprint_workflow.py:4688`.

A concrete source-derived schedule is a real USR1 delivered while the helper's wait-entry log or marker is executing after its handler has left deferral. Those callbacks run under observe at `/private/tmp/s961-f375-installed-full-controls4/helper_edges.py:143` and `/private/tmp/s961-f375-installed-full-controls4/support.py:160`. The actual nested handler raises. The observer catches that real interruption, classifies it as an observer failure and may deliver it to retain_error, which stores the object without re-raising. Execution then continues to the genuine actual_wait call at `/private/tmp/s961-f375-installed-full-controls4/support.py:163` instead of following the handler's immediate unwind into the helper's cleanup. An eventual refusal carrying the same exception object does not preserve that actual control-flow boundary.

The same broad suppression exists if a real control exception arrives during owner discovery or delivery at `/private/tmp/s961-f375-installed-full-controls4/support.py:125`. Authenticating the receiver's code/globals does not distinguish an ordinary observer persistence fault from a real handler-raised control exception. InterruptedError is an OSError subclass, so merely narrowing the catch to OSError would still swallow this demonstrated path.

The logger also loses its own earliest persistence failure. An actual write or fsync error inside log followed by an actual close error causes the finally block at `/private/tmp/s961-f375-installed-full-controls4/support.py:34` to propagate the later close exception instead. emit has the same shape at `/private/tmp/s961-f375-installed-full-controls4/support.py:48`. EdgeObservations then receives the later exception as its first observer error. Python's exception context may still show the earlier failure, but its actual first object and saved traceback are not the primary retained error required by this contract.

The new focused controls use declared OSError persistence faults at `/private/tmp/s961-f375-installed-full-controls4/cases.py:877`, raised directly from the logging callback at `/private/tmp/s961-f375-installed-full-controls4/cases.py:912`. The declared wait-boundary OSError controls do preserve the prior operation object before a later callback error. They do not discriminate a genuine installed RemoteNotice interruption inside logging, nor a real write/fsync failure followed by a separate close failure within the logger. This is the same D16 first-outcome invariant on remaining inputs, not a new PID-race finding.

Recommendation: separate observer persistence-fault retention from actual control exceptions. Preserve the genuine admitted handler's original exception object, saved trace and immediate unwind at its reached frontier, while keeping the real child handle protected through handoff or actual fallback closure. Do not consume that exception simply by routing it into an accumulator. Apply the rule across observe, owner discovery/delivery and wrapped wait callbacks. Protect log and emit's own descriptor-finalization paths so a first write/fsync error stays primary and a later close error is supplemental. Add actual future discriminators using the genuine installed helper/RemoteNotice signal route during observer persistence, assert the expected wait/cleanup frontier rather than only final exception identity, and pair write/fsync failures with distinct later close faults. Retain actual child/PID/wait/pipe custody, successful TERM accounting and the immutable helper. No fake cleanup receipt, KILL or unknown/group rescue is authorized.

These are source-derived counterexamples. No signal, persistence fault or control was executed in this review.

## D15 source closure

The TERM hook now derives its guard from the actual registered known owner and the actual Maturin PID/group, rather than a row-name whitelist at `/private/tmp/s961-f375-installed-full-controls4/helper_edges.py:193`. Every such Maturin TERM consumer requires its protected PID/PPID/PGID entry, including both S15 early persistence variants. Original before-Popen and primary/observed receipt injections remain in place. Startup failure stays explicit and blocks stream credit after real known cleanup. Missing files never become an empty roster.

The two new shared S15 variants hold the actual actor after protected entry until the shared guard releases it, and require a real TERM call at `/private/tmp/s961-f375-installed-full-controls4/cases.py:830`. The unproved-startup variant reaches the declared closed pre-import branch and requires its actual failed guard, signal exit, 20-second wait argument and retained failure. It is expressly separate from a successful stream row or a frozen-helper lease. No D15 source defect remains.

## Instrumentation ownership and focused controls

Both Popen adapters now register actual handles before fallible logging or wait decoration. Actual returned waits and raised operation errors are separated from their observation callbacks. Successful actual TERM and handler operations return their real result for the ordinary helper's accounting. Protected wrapper and integration finalizers consume actual edge rosters after normal owner cleanup.

Helper error routing requires the actual active compatibility_process code/globals, exact retain_error closure code/globals and its current lease/pending/timeout cells. Wrapper routing requires an actual Source3 shim/nested or protocol observe_identity frame and the actual LocalFailures type. Explicit focused-fixture accumulators are labelled separately. The new shared class has two concrete consumers and owns real error/resource finalization, rather than merely forwarding.

If no returned wait was observed, the finalizer performs a bounded call to the original wait method on the actual registered handle, closes real pipes and records unresolved ownership honestly. It sends no fallback signal. A deliberately unhanded child remains absent from the immutable helper's own lease, with the separate actual edge fallback proof retained. It is not retrospectively installed as a supervised helper child. These source changes close the original post-Popen logging handoff hole for ordinary persistence exceptions, while D16 above still blocks full closure.

The 23 added alternatives were traced individually: both actual S15 consumers, unproved entry, Maturin-tagged/helper-observer Popen logs, wait-entry/return/raised logs, successful helper TERM accounting, actual handler installation/restoration, decoration refusal, unhanded fallback, wrapper Cargo/ps Popen logs, wrapper wait-entry/return/raised logs, wrapper individual signal return, both wrapper decoration/fallback paths and the two genuine Source3 wrapper-owner routes. Each uses declared actual Python/ps fixtures and assertions for actual PID sets, returned waits, pipe closure, cause/trace and provenance. Direct focused alternatives are not relabelled as actual Cargo or native execution. The original 138-row-slot coverage remains, including all seven C25 frontiers, C17 mutation, S17 predicate isolation and earlier actor fault variants.

D11's actual post-Cargo OUT_DIR frontier, D12's genuine stdlib wait-frame discriminator, D13's independent callable predicates and D14's actor-owned observer/wrapper/pending-child finalizers remain source-closed under their original scope. D16 is the remaining instrumentation outcome failure, not a reason to weaken those existing controls.

## Preservation and authority limits

The unchanged production source retains Q178/Q179's actual extraction and protected surviving-stage/error policy. Exact source correspondence supports applicability only, not execution. Historical Source2 actual18 plus35 remains Source2 evidence. No previous aggregate result is relabelled as the current 161-call campaign.

S24/S28 keep their intentional unsafe or unobserved historical inner outcomes, with incidental observer/wrapper resources still required and later actual known-group quiet before dependent rows. The new S24 check refuses intentional owner exit after a known instrumentation failure. No later census cleans an old lease, and no new unsafe-lifetime waiver is supplied by an unhanded helper attempt whose real child is proved separately by an edge owner.

Outcome-specific admission must be refreshed to the final repaired carrier, its exact 161-or-successor mapping and authentic edge receipt families. Code4, whole-source applicability, its independent changed-admission review and actual admission controls remain separate. The production gate is unchanged. No actual control-only grant or automatic build authority follows this report.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Execution and handback

No candidate import, function, AST, schema validator, controller, helper, control, process probe, Cargo, uv, install, native/product import, network or cleanup operation ran. Review checks were read-only source/data authentication. No Source, HOME, Target or Git/status state changed. Only this report was written under INT's exclusive report-only lease. Return ownership for distinct D16 remediation, then fresh independent source review. All current 161 controls, actual adoption, installed3.9/3.12 nodes, all15 bridges, mutants/restoration, scoped verification, integration and final sprint gates remain pending. Q162 individual real production direct-probe evidence remains UNOBSERVED.
