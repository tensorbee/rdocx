# F-X387 observer controls source pass 2

Verdict: 3 defects, 0 smells and 0 nitpicks. Continued Q241 and Q242 remain open in the new infrastructure consumers. New Q243 blocks genuine helper loading. Q239 and Q240 are source-closed only. All34 proposed top-level records remain UNEXECUTED.

## Reviewed state and independence

Packet: `/private/tmp/s961-f387-native-observer-controls-proposal2`. HANDOVER SHA-256: `0e0737e1e16443c7596e1bbd20a18b448dcf2f251c481094c8a8faea677617c6`. Manifest SHA-256: `eaea7b954bc15366b04643db34a914bfce1928a219910d8bccd89efc44e3e991`. File-only checks authenticated all3035 payloads and39659768 bytes, exact membership, regular single-link files, hashes, sizes, permission/full modes and mtimes. All3004 named preserved objects matched, comprising1493 control1 objects and1511 native9 objects. The27-row native9 requirements matrix is exact.

This reviewer authored native7 and authored the native9 source review17b4b05e, not controls1 or controls2. The independent native7 baseline85479ca4 and native9 source assessment remain their original evidence with inherited-author limits. This pass independently assesses the new control program and composition. It supplies no blanket independent approval of this reviewer's inherited native7 material. Control1 reporta3e4a5e remains immutable.

All carrier/ADMIT citations below are within the reviewed packet. No candidate import, AST, function, unit, helper, ABI/libproc, OS/process, sampler, Cargo or Native operation ran.

## D1, continued Q241: infrastructure early failures bypass actual file disposition

`carrier.py:503` opens the actual synthetic sample fixture output using original_open outside the shared object registry. `carrier.py:505` then opens a tracked actual reader, but its read and assertion at line506 precede the release gate at line512. A genuine fixture write/close or reader read/assert failure propagates through the finally at lines514-515, which only restores seams. It skips the same-resource qualification at lines518-523.

The outer `CaseOwner.execute` catches that failure at `carrier.py:369`. Its supplied qualification at `carrier.py:630` checks profile state, REAL_FDS and the Root guard, not this module's retained OWNED_FILES. The campaign can continue with the actual fixture writer or tracked reader unqualified. Failure status alone is not actual resource disposition. The healthy source path and the two intended injected close faults do not close this early-error path.

Recommendation: apply the existing shared file/resource invariant to the entire infrastructure action. Register fixture output as well as reader objects. After restoring fault seams, unconditionally qualify every same actual resource before either return or re-raise. Preserve close attempts and hold the live owner on unresolved disposition. Add genuine early fixture-write/close and reader-read failure discriminators, retaining original bytes and actual close evidence. Do not clear maps or infer closure from process exit. This is the continued carrier resource invariant Q241, not new OS observation or a new finding ID.

## D2, continued Q242: inner first error is lost on later infrastructure failure

`carrier.py:480` creates genuine early E/tb and `carrier.py:482` owns it in the inner CaseOwner. A later actual fixture IO/read failure at lines503-506 is not caught into that owner. Restoration at lines514-515 does not re-raise its saved E. The caller at `carrier.py:366` receives later F and records F as its first error at line369. E never reaches the caller through the provisional result, because the function did not return. The intended first-cause guarantee therefore fails on this real required stage.

The same ownership gap exists around required post-action validation and qualification in `check_record_owner`. Assertions at `carrier.py:466` and line467 and restored-resource qualification at line470 precede the provisional return at line471, without protecting the entire stage or propagating the nested owner's first object on failure. Protecting only the real_record invocation does not cover the later required consumer.

Recommendation: use one actual error ownership path through each complete nested action, including construction, read, restoration, validation, same-resource qualification, representation and re-raise. Transfer or propagate genuine E/tb before a later required stage can escape. Later F must remain fatal supplemental and cannot satisfy the control. Add actual E plus early reader/write and post-attempt qualification/meta F discriminators, including the authentic native8 baseline path. Retain the original traceback and genuine later fault object. This is continued Q242, not a new first-cause ID.

## D3, new Q243: genuine helper dependency is never admitted or loaded

`carrier.py:625` executes the genuine helper through `load_module` at lines528-531 before the baseline or any native9 case. The exact retained helper `before/scripts/sprint_workflow.py:58` attempts a relative prose_check import, then at line61 requires absolute prose_check. The standalone module has no package context.

`ADMIT.py:74` authenticates only sprint_workflow.py. Its admitted context at line82 contains helper_bytes but no prose_check bytes or module. Neither active entry loads that dependency. A fresh pinned Python -I -B entry therefore has no admitted prose_check available and fails helper loading before the campaign. An ambient module would instead be unbound evidence. This is a source-supported prerequisite failure, not a claimed observed runtime failure.

Recommendation: admit the exact Source6 prose_check member and hash through its original manifest/full-row binding before any helper import. Pass cached bytes, refuse a preexisting module and load that exact dependency before the helper in an explicitly owned module context. Restore the context on every required path. Cover fresh isolated valid load and actual missing/drifted dependency refusals. Apply this to all helper consumers, including the worker unit and separately gated OS tier. Do not alter helper source, use a fabricated helper or rely on ambient import search.

## Complete consumer inventory and repeated-gap escalation

| Consumer | Actual ownership and remaining obligation |
| --- | --- |
| UnitWorld and check_run, lines45 and178 | Fake PID/clock/file/group observations are explicitly untrusted. Genuine source exceptions are retained locally and transferred provisionally after assertions and restoration. The shared first-owner repair must include those post-attempt stages rather than adding one catch at the example only. |
| check_fact, line241 | Exact source functions consume finite untrusted facts. Restoration and validation precede provisional propagation. Include this consumer in the first-error inventory. |
| check_worker, line273 | Exact source worker and keep code run through a declared unit supervisor binding. Profile/module/patch restoration and exact supplemental validation are mandatory stages. Dependency admission and first-error propagation must cover all of them. |
| CaseOwner, line354 | Owns thrown or returned provisional E before later result construction, record and qualification. It cannot own an inner E that never escapes the action. |
| real_record and qualification, lines384-438 | Real exclusive descriptors have retained histories and actual close-return qualification. Unknown descriptors enter live containment. This does not cover Python file objects omitted by another consumer. |
| check_record_owner, line440 | Four real writer-fault discriminators exercise unexpected E and authentic native8 baseline E. D2 requires the entire validation/restoration/qualification consumer to preserve that nested first error. |
| check_os_release, line478 | Genuine owned IO only, no ABI/process fact. D1 and D2 identify its early-error ownership and closure escapes. |
| real_os_tier, line533 | Separately denied actual owned-process/ABI tier. The normal code tracks fixture/sample objects and runs a resource gate before and after final persistence. That release barrier must not be weakened while repairing infrastructure consumers. |
| main, line610 | Separates27 literal requirements,28 native9 variants,1 native8 RED record and6 infrastructure records. Campaign construction/persistence/qualification remain mandatory. Q243 currently prevents reaching this campaign. |
| ADMIT, read/packet/main at lines13/44/56 | Root-first descriptor/cached admission precedes candidate loading. Complete membership relies on separately adopted Root preflight. Q243 must close the transitive executable dependency, not merely pin the direct helper file. |

This is the required shared-owner/resource/dependency reassessment after repeated stage escapes. Remediation must audit these callers together and preserve independently meaningful discriminators. No source fix was made in this review.

## Source closures and qualification limits

Q239 is source-closed: `carrier.py:101` distinguishes initial versus post-deadline identities, `carrier.py:131` keeps both O11 variants live to the deadline, and `carrier.py:228` requires exact actual source-frame/deadline witnesses and no signal. The good-initial drift variant and stable-wrong-initial companion exercise different guards. These remain synthetic timing/identity inputs, not actual process evidence.

Q240 is source-closed: `carrier.py:312` identifies the exact nested keep code. The scoped profile observes the genuine R object and origin. `carrier.py:334` requires that witness and exact source-produced operation.actual_errors phase/type/message/trace. Deleting the later supplemental entry fails independently of E remaining first. No raw-R JSON field or modified candidate keep result is introduced.

The separate authentic native8 O03 baseline remains expected RED only. Its two extra replays inside infrastructure fault controls do not count as native9 GREEN. All34 top-level records, actual IO/FD outcomes and the separate OS tier remain unexecuted. New reviewed source, trusted Root admission/grants, actual terminal raw/wait/resource evidence and independent adoption remain required before any diagnostic execution. No original C2, full20, Source application, provider, feature or final sprint acceptance follows.

The exact report prose check completed with0 violations. Review ends with this report.
