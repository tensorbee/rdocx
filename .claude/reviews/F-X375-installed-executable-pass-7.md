# F-X375 installed executable and full70 carrier pass 7

Independent nonauthor review of frozen Carrier5 and whole Source3 applicability. Verdict: 0 defects, 0 smells, 0 nitpicks. D16/Q192 is closed in source. D15 remains source-closed. All 70 IDs and 174 variant calls remain UNEXECUTED and unadopted. This report grants no source adoption, controls, build or feature completion.

## Scope and authenticated custody

Read `/private/tmp/s961-f375-installed-full-controls5/HANDOVER.md` first, SHA-256 `e1475b915f1563317328e6f6fcda5872c4e4b1521014337a77da27591369b1a1`. Read the complete actual independent pass6 report, current and historical SCOPE sections, Carrier5 derivation/source audit/effective dispatch, complete ROW-MAP, changed code and preservation records. The manifest SHA-256 is `c3ad6c02ac2f62419bf051a644e9a5a596618c278637945c52eab44726fe234a`. All 1,380 payload members, 23,870,592 bytes, authenticate against their exact hashes, lengths, full modes and nanosecond mtimes, with zero mismatch.

Authenticated the complete 680-file Carrier4 beforeimage, including its manifest and older custody. All 672 unchanged copied predecessor members other than that predecessor manifest retain exact bytes, full modes and mtimes. The seven changed copied members are HANDOVER, SCOPE, grant template, ROW-MAP, support.py, cases.py and worker.py. Independently reconstructed all seven complete forward/inverse diff pairs from their actual before/after texts. The recorded 680 physical original before/after rows agree exactly. This is documentary custody, not a fresh observation of the original processes or an access-time stability claim.

The current 18 carrier/Source3 Python files total 5,836 lines. The only changed Python members are support, cases and worker. All eight production Source3 modules, its identity, ordinary helper, helper/wrapper edges and D15 actor/startup sources remain exact. Full applicability to the preceding actual source reviews was assessed through that complete correspondence, the whole current dispatch and the shared support changes, rather than treating prior dynamic outcomes as current results.

| Current input | SHA-256 |
|---|---|
| Source3 identity | `19d6b719b6522746d4a45a85a44db08e6da56d7f589efd5dbe986aa169bf0b97` |
| Production controller | `dfb9200e608c7d2606295d1f5fbdaaed6a1d03f81cc31fa1e070cd8126844fd7` |
| Ordinary helper | `4c2abde20ad682f71e0cace3062b99db1d5ac64e8caa0489bc040d1a768e5e7a` |
| ROW-MAP | `661b05e7ba456f42f0b51e11aec1cd264aa26a8bc04ae82fd170aeaf13379ba7` |
| Shared support | `60e598c526ca4147d242a6aff59759258ee8f7dc9f2687b3cc705cfcaffed68d` |
| Cases | `5819430d7e279a87a54f670f3b68adebb0efe9f431648f639fbf9ff2cab144c2` |
| Worker | `2bfb9f468527b36a90e17b38f82cf867878cdb88908a3224da070a82735f561c` |

All original 70 IDs, literal inputs, literal expected observations and prior 161 variant slots/callables remain unchanged and ordered. The 13 appended C32 variants are nine observer_control_case calls and four observer_descriptor_case calls. All 174 effective dispatch records exactly match ROW-MAP and the real function declaration at their recorded source line. The worker registry actually imports and resolves both new functions. These checks establish authored source coverage only.

## D16 source closure

The operational persistence boundary at `/private/tmp/s961-f375-installed-full-controls5/support.py:28` defers only OSError excluding InterruptedError. This explicitly avoids the earlier subclass mistake. `observe` at support.py:195 records and immediately bare-raises every InterruptedError and non-OSError from its actual callback. Owner discovery and delivery have the same immediate-unwind branch at support.py:176 and :189. No callback error in that domain is turned into a normal observer return followed by the main wait.

The earlier persistence or actual wait operation is retained before fallible owner discovery at support.py:168. Immediate control retention is separate from actual helper/caller history. The merge at support.py:278 retains a returned caller's actual primary and saved trace, or an independently captured existing owner primary when the caller returned normally. Earlier edge IO and operation errors retain their own records and become separate supplemental facts. A control that interrupted a wait-error observer is not rewritten into the earlier wait exception that the genuine helper never caught. No global error chronology is fabricated from exception membership or type.

The current helper error-owner route still authenticates the actual active compatibility_process code/globals and its exact retain_error closure/current cells at helper_edges.py:35. The wrapper route remains source-qualified to actual Source3 owners. Explicit focused-fixture receivers retain their declared separate provenance. Exception type alone supplies no installed-handler authenticity credit.

Both real descriptor writers now use `persist_observer` at support.py:44. Its actual write loop, fsync and close retain the first write/fsync object and saved traceback. A later close fault is retained with its actual object/trace as supplemental. If ordinary persistence failed first and a genuine control interrupts close, the later control bare-unwinds with the earlier IO stored separately at support.py:66. A control from the body remains primary after actual close, with an ordinary close failure supplemental. The two actual consumers remain log and emit at support.py:76 and :85, preserving their JSON bytes, append/exclusive flags, modes and ordinary log lock. This shared owner performs real IO and finalization rather than forwarding.

The unchanged D15 startup barrier is a distinct cleanup-owned path: the frozen helper has already entered its deferring finalizer before requesting its known Maturin TERM. Its retained startup refusal and actual TERM return policy remain intentional. That bounded cleanup policy is not confused with the nondeferred callback frontiers whose immediate unwind D16 required. No production helper behavior was edited.

No source defect remains in D16's assessed interruption, first-error, descriptor or ownership contracts. These are static conclusions. They are not observations that a handler ran, a descriptor closed or a child was waited.

## New genuine signal discriminators

Read all nine alternatives in `/private/tmp/s961-f375-installed-full-controls5/cases.py:1096` through their actual assertions. Each future signal targets only the known current worker with real OS USR1. Before sending, cases.py:1108 requires the exact installed handler object, code, globals, qualname, active genuine RemoteNotice and actual defer_term false. After the actual raise, cases.py:1123 requires both the immutable helper handler frame and genuine RemoteNotice.on_notice frame/globals/self in the thrown traceback. A manufactured InterruptedError or cloned handler cannot satisfy those checks.

The nine explicit future frontiers are:

- Real log RAW_WRITE before main wait.
- Real emit marker RAW_WRITE before main wait.
- Admitted error-owner discovery after an earlier actual IO fault.
- Admitted owner delivery before that IO reaches retain_error.
- Observer ps post-Popen logging before handle transfer.
- Actual wait-error logging after a real TimeoutExpired.
- Returned-wait logging after the real main wait completed.
- Descriptor close after an earlier declared write failure.
- Descriptor close after an earlier declared fsync failure.

The routing wrappers call the real admission first and label their declared control frontier. They do not impersonate the frozen retain_error receiver. IO/control records retain their separate original traceback suffixes. Actual syscall return and actual raised exception remain separate observations.

The decisive checks at cases.py:1202 preserve the genuine helper primary object and saved trace, then require actual helper cleanup and complete edge child custody. For pre-wait interruptions, only cleanup zero/20-second waits may occur. The returned-wait variant requires its returned main wait, subsequent cleanup zero-wait and no unnecessary TERM. The wait-error variant requires the actual earlier TimeoutExpired in edge custody, a real control as helper primary with timed_out false and subsequent cleanup zero/20-second waits. Thus an eventual matching exception object after a swallowed interruption cannot pass.

Cases.py:1228 requires the sole accounted actual helper-owned TERM where appropriate. The unhanded ps variant at cases.py:1231 requires the separately registered real observer handle's bounded fallback wait and pipe closure. Signal dispositions must be restored at cases.py:1243. All these are required future observations, not source-derived PASS records.

## Descriptor fault pairs and resource ownership

The four alternatives at `/private/tmp/s961-f375-installed-full-controls5/cases.py:1049` cross log/emit and write/fsync. They use declared errno callback faults rather than claiming the physical disk filled. Their later close callback first performs the actual RAW_CLOSE, records its returned disposition, then raises a distinct actual exception. Cases.py:1080 requires the first IO object, its original trace suffix, one actual corresponding descriptor close, and the distinct later close object/saved traceback. Incomplete capture remains explicitly unqualified.

Both Popen adapters retain real handle registration before fallible logging, decoration or handoff. The helper adapter remains at helper_edges.py:135 and the wrapper adapter at edges.py:231. The shared wait wrapper at support.py:211 separates original wait returns/raises from observer callbacks, and the fallback finalizer at support.py:230 visits actual registered children, performs bounded original-handle waits where needed and closes actual pipes. It sends no signal and grants no group rescue. Unresolved ownership refuses adoption.

The new unhanded ps case does not place an absent child into the immutable helper's lease. Its separate edge record must prove actual wait and pipe closure. Successful ordinary helper TERM accounting still selects the authentic 20-second wait through the unchanged helper. Actual handler install/restoration and successful wrapper signal returns retain their genuine return/error policy. The prior focused wait, return, raised, decoration, ownership and explicit receiver controls remain present, with the new shared support behavior applied to them.

## Complete original coverage and source applicability

The entire effective 174-slot map was assessed, not only the 13 additions. Original stream/raw/spool/UTF-8/CRLF/replay and content controls, config/package/wheel/cache/record predicates, seven distinct C25 signal frontiers, callable isolation, actor faults and shared startup lifetime alternatives remain on their actual callables. Earlier D11-D14 source closures remain applicable: post-Cargo reported OUT_DIR mutation and specific refusal, genuine stdlib wait-frame signal provenance, independent handler predicates and complete actor launch/wait/pipe ownership. No trace-model or fake full70 adoption is introduced.

D15 remains source-closed through the unchanged shared actual known-Maturin entry invariant at helper_edges.py:193. It is not a row-name whitelist and never treats a missing roster as zero children. Protected entry, explicit pre-entry branch, PID/PPID/PGID custody, the actual sole TERM return and failed-startup refusal retain their reviewed boundaries. Earlier actor/wrapper/pending-child ownership and exceptional finalizers remain exact.

Production Source3 retains Q178's actual private extractions and Q179's protected surviving-stage custody, original caller order, first cause/trace and one-copy bound. Its eight-module identity and ordinary helper remain exact. Historical Source2 actual18 plus35 evidence stays separately attributed and is not relabeled as any current control result.

S24 finished-owner and S28 leader-reaped/group-still-live preserve their unsafe or unobserved historical inner leases. Later real known-group quiet remains mandatory before dependent work and never cleans those old bytes retrospectively. Their incidental actor/wrapper/observer resources still require actual custody. No KILL, unknown-process signal or extra group rescue is added.

The unchanged production admission gate is still separate. Truthful outcome-specific Code4/adoption must bind this exact 174-slot mapping and authentic ordinary/helper/edge receipt families, with its own reviewed implementation, actual controls and Root adoption. The current aggregate campaign cannot supply that grant or automatic build permission.

## Findings and remaining gates

Defects: 0. Smells: 0. Nitpicks: 0.

There is no surviving D16 source finding requiring another remediation patch in this pass. Actual dynamic qualification remains pending for every one of the 174 calls. Root must independently authenticate the complete packet and selected tools, then decide an exact separate control-only grant. This clean report supplies neither that grant nor confirmation execution. No additional confirmation review is required merely because this source pass is clean.

Actual source adoption, truthful changed-admission controls, installed Python3.9/3.12 nodes and all 15 bridges, compiled mutants/restoration, scoped verification, integration and final sprint gates remain pending. Q162 individual real production direct-probe evidence remains UNOBSERVED. None of those outcomes follows from static source closure.

## Execution and handback

Review operations were read-only shell/text inspection and standard-library file/hash/JSON/stat/diff checks. No candidate import, authored function, AST, controller, control, helper, process probe, signal, Cargo/compiler, uv/install, product/native import, network or cleanup operation ran. Tool-command shell/Python metadata checks are not represented as absence of all operating-system processes. No Source, HOME, Target, Git/status, plan or shared state changed. Only this report was written under INT's exclusive report-only lease and checked by the repository prose scanner. The pass ends here and returns the report and lease to INT.
