# F-X387 observer controls source pass 3

Verdict: 2 defects, 0 smells and 0 nitpicks. Continued Q241 and Q242 remain open at the preloader/dependency-child handoff. Q243 is source-closed only. All42 proposed top-level records remain UNEXECUTED.

## Reviewed state and independence

Packet: `/private/tmp/s961-f387-native-observer-controls-proposal3`. HANDOVER SHA-256: `8dde1633d8595830491ecc2e6d54b883745a78547ed732d7e4b9acfdb24ea865`. Manifest SHA-256: `06599d82a61bcc0966b05f72382fce8bb06a2589f1204d472af0c73bbb88f754`. All4581 payloads and63977617 bytes independently matched hashes, sizes, permission/full modes, mtimes, regular single-link status and complete membership. All4547 named preserved objects matched, comprising3036 control2 objects and1511 native9 objects.

This reviewer authored native7 and wrote native9 source review17b4b05e, not controls3. Retain independent native7 baseline85479ca4, native9 source assessment and control2 report8e77f42f with their original inherited-author limits. This pass independently assesses the new complete carrier/preloader/dependency composition. It does not independently reapprove this reviewer's inherited source or documentary ledgers. No AST, candidate import/function, unit, process, OS/ABI/libproc, helper, sampler, Cargo or Native action ran.

## D1, continued Q241: returned descriptor precedes its ownership registration

`ADMIT.py:16` enters track_fd with a real returned handle, but calls os.fstat at line17 before inserting any FDS or FD_HISTORY entry at lines18-20. In read, the returned descriptor is placed in the local chain before that call. If the first real fstat or registration operation raises, the finally calls close_fd. Its lookup at `ADMIT.py:23` requires an existing history entry and raises StopIteration instead of performing the actual close when registration did not complete. qualify_fds sees no registered owner and can propagate the original error with that descriptor still unqualified.

`ADMIT.py:138` also calls track_fd immediately after a real record open, before entering child_record's protected try/finally. The same initial registration error bypasses all its record finalization. This contradicts the proposed all-open-path actual-resource invariant. No actual leak is claimed to have occurred because nothing executed.

Recommendation: acquire known-returned-handle custody and explicit unknown-identity state before fallible fstat or observer bookkeeping. Protect registration itself in every reader/child-record opener. Preserve first E and actual later close/qualification F, attempt a real close only through its known owner, and contain unresolved original identity/disposition rather than dropping it from the roster. Add genuine first-fstat/registration failure discriminators for read and child_record, with same-resource close evidence and no map-clearing or process-exit credit. This is continued Q241 across the new preloader consumer.

## D2, continued Q242: expected input error can hide a fatal later close failure

ADMIT.read and qualify_fds retain actual later close/qualification failures in the earlier error's preloader_close_supplementals. `ADMIT.py:34` through line45 can return the same first E after a separate successful resource-close retry, with actual F still supplemental. Resource disposition and diagnostic failure are distinct.

For D02, a genuine missing prose leaf produces expected FileNotFoundError E. If a later ancestor-descriptor close F occurs and resource retry succeeds, read still raises E. `ADMIT.py:209` matches only the expected type/frontier, and keep at lines170-174 neither imports the existing primitive supplemental objects/traces nor marks them fatal. FDS can be empty, matched true and helper_imported false, so the result at lines223-227 and return0 at line240 can qualify that negative despite actual later required IO failure.

The final qualification at `ADMIT.py:232` through line235 reinforces the mistake by setting fatal only when the first object changes. A later F appended while E remains the correct first object is not made fatal. Exact E preservation alone therefore does not establish a valid control.

Recommendation: use the same child owner through primitive read/close, input matching, context restoration, representation, record and final qualification. Import each actual close/qualification supplemental object and saved traceback. Any later F remains fatal even when E is preserved and a separate real close qualifies the resource. Retain those facts in the actual result or failure custody. Add a genuine missing-leaf E plus close F plus successful same-resource retry discriminator that must remain failed, with E primary and F supplemental. This continues Q242's complete-stage first/fatal invariant rather than allocating a new ID.

## Complete owner and resource handoff inventory

| Consumer | Assessed state |
| --- | --- |
| Carrier ConsumerScope, carrier.py23 | Begins before complete consumer setup, restores registered seams and qualifies registered actual module/file/descriptor resources before return or re-raise. UnitWorld files and fake descriptor sentinels remain explicitly nonphysical. |
| check_run/check_fact/check_worker, carrier.py278/344/380 | Exact source errors transfer before later restoration/assertions. Worker alias/profile/exec and prose contexts have registered restoration. Q239 timing/identity and Q240 exact keep-R plus serialized supplemental discrimination remain source-closed. |
| check_record_owner, carrier.py576 | Nested real E/F owners transfer first objects immediately. Required validation and post-attempt resource qualification are under complete consumer ownership. Actual record close history remains separate from expected negative status. |
| check_os_release/check_early_stage, carrier.py617/681 | Actual fixture writer and reader are enrolled before IO. Complete-consumer restoration and same-object qualification cover early writer/read/close and post-qualification faults. Four new genuine IO discriminators preserve their failed inner-consumer scope without claiming ABI/process evidence. |
| real_os_tier, carrier.py741 | Separately denied actual process/ABI tier retains original wait/group requirements and file/descriptor barriers before and after final persistence. No physical qualification is inferred from unit doubles. |
| check_dependency_process, carrier.py820 | Actual fresh ordinary child is separately permission-gated. Parent records actual argv/cwd/PID/wait and tracked regular output closure. Child error/resource handoff at ADMIT remains defective as D1/D2 describe. |
| ADMIT readers and child_record, ADMIT.py47/136 | Root-first no-follow cached reads and descriptor retry/containment exist, but initial returned-FD registration must precede fstat and all fallible bookkeeping. |
| dependency_case, ADMIT.py156 | Input matching, expected negative and final resource qualification need one owner that imports primitive supplemental failures. Empty FDS after retry cannot erase an actual earlier close F. |
| ProseContext/helper_scoped, ADMIT.py111 and carrier.py74 | Exact cached prose precedes every unchanged helper execution. Ambient modules refuse, owned identity restores, and candidate/helper bodies remain immutable. |
| Actual case/campaign callers | Required artifact/qualification remains provisional before case admission. Baseline RED, native9 units, physical IO and fresh dependency children remain separate result classes. No completed case supplies original C2 or full20 credit. |

These are shared-consumer remediation requirements. Fixing only one open site or one expected D02 example is insufficient. No remediation occurred in this review.

## Dependency source closure and preserved controls

The original Source6 manifest hash independently matches `f7cb7f8b86d8cf963261c85856ae55682ed96b8d009636956f5161d90c273426`. Actual prose_check hash is `8301fdcea76538a487d75f49401799824fa91cc296f84b79d415e549ab8b5e85`. Helper hash remains `4c2abde20ad682f71e0cace3062b99db1d5ac64e8caa0489bc040d1a768e5e7a`. Both actual member rows and cached native9 reference bytes matched hashes, sizes, permissions/full modes and mtimes.

ADMIT.source6_dependencies at line95 authenticates those members before imports. ProseContext refuses ambient module state and restores only its exact identity. Main, worker unit, OS helper and fresh dependency loads use this context. This closes Q243's missing transitive import at source level. The four genuine fresh-isolated valid/missing/drift/ambient process cases are authored requirements, not actual dependency proof. Their error qualification still needs D1/D2 remediation.

The exact matrix retains27 literal native9 requirements with28 unit variants. One native8 known-RED record remains separate. Ten infrastructure records and four dependency-process records give42 proposed top-level records. Two additional native8 replays inside persistence faults never become native9 GREEN counts. All remain unexecuted. Original target60/worker120, fresh expected identity, source/Root guards, first source errors and native9 source bytes remain preserved.

## Pending gates

A different-agent successor review, trusted Root initial admission, fresh explicit grants and actual terminal raw/wait/context/first-error/resource assessment remain necessary. The OS tier, real C2, full20, source application, provider/product/native-story and final sprint gates are separate. No actual process, FD-close disposition, successful dependency result or passing control is inferred from this source pass.

The exact report prose gate completed with0 violations. Review ends with this report.
