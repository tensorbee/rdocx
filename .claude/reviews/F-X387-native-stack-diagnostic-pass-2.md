# F-X387 native diagnostic8 source pass2

Verdict:1continued defect, Q-S961-INT-237. Smells:0. Nitpicks:0. Q238 has source-only closure of the cited deadline/ownership paths. All candidate, OS/ABI, sampler, helper and control execution remains UNEXECUTED.

## Independence and exact inputs

Diagnostic8 author f386 ended this normal source phase before review. This reviewer independently assesses its changed containment/resource/deadline logic and complete call composition. This reviewer authored inherited diagnostic7 and does not claim a fresh independent verdict on that base. Retain independent diagnostic7 report85479ca44a181141f24a6fd520ea5705bf70dc732822fd4268d8a33c9518d550, which identified Q237/Q238, together with its explicit inherited controls5 author limitation. Prior independent controls5 and diagnostic6 source/actual reports remain separate authority, not current execution evidence.

Read /private/tmp/s961-f387-characterization-controls-proposal8/HANDOVER.md first, SHA25635fa2f57805d702dbf127d8eaba151d92ba9ededa7e4a09f570c6e7a0fae1725. Manifest SHA25674bc37c9ee572837778e046c9c8b7a15dffed03db4c4870d27231f8cd581f561. Authenticated all1470regular payloads,15490052bytes, hash/size/full mode/mtime, complete membership, no aliases and single-link files, with zero discrepancy. All1431specific predecessor7 physical beforeimages match their actual retained rows. Eight full forward/inverse pairs match actual texts, including complete-context program pairs and the newly added24control requirement matrix.

Current native_monitor.py SHA256e2a0f13f75de289c5a490f39ccd69283d8170151f8f9a679f44b0588beec5f25 is37958bytes. Runner8617d2890811f290d36356b94f329c5b17e4855d38afaa221876888d5c054804, carrierf8bab18483c9cb0f671d9dcb33f509caffdaf80877ddcbba6d906c056b6a0e6f and ordinary childb878c80722b005e324c2365570e0b554984e9fc6dbc69bb35b456b3f54e3e1b4 remain exact frozen current entries. Carrier and runner change only namespace relative to inherited7. MATRIX20 is byte-exact. Source6 manifestf7cb7f8b remains unchanged and no actual Source2 TREE/Target access occurred.

## D1, continued Q237, a failed earlier group-observer file close can escape the release barrier

At /private/tmp/s961-f387-characterization-controls-proposal8/native_monitor.py:273, each group-census output is a Python file object opened through Path.open. It is not entered into OWNED_FDS, whose primitive records only explicit owned_open descriptors. The actual close is at :289. A real failure is retained and raised at :290 to :295, including an error traceback that can retain the still-open output object.

Parent resource qualification catches that error at native_monitor.py:467 to :469 and tries another census. A later successful census can set qualified true at :464 to :465 and leave the finite loop. The release checks at :473 and :482 inspect only OWNED_FDS and the separate worker.log close flag. They do not inspect or qualify the failed file object from the earlier group-census attempt.

Concrete source path: all worker/helper leaders have returned and their groups are absent, but the first group-observer output close fails before actual closure. The next census returns a valid absent-group result and closes its own new file. The first error is retained, so status becomes FAILED_WITH_RESOURCES_QUALIFIED at :475, but the thread can still return with its earlier parent file close unqualified. Failure status prevents observational PASS, yet does not keep that unresolved parent resource contained. The same Q237 invariant covers release of file resources as well as groups. No fault or process was executed to establish this source counterexample.

Recommendation adopted by Root: use a shared explicit registry/disposition for every parent observer file object and descriptor across all attempts, including all group-observer logs and worker.log. Retain actual returned close outcomes and unresolved objects with original errors. Before final thread/parent release, require actual qualified closure for every registered object. A later successful census or reaped leader cannot clear an earlier file resource. Unresolved closure must enter the same fatal live-owner containment, with no fake close, map clear or process-exit proof. Add a genuine group-log close failure followed by a later successful group census discriminator, proving no final release until the earlier close is separately qualified. Reassess every observer file consumer sharing the ownership boundary, not only the cited example.

## Q237 group/resource remediation assessed

At native_monitor.py:509 to :512, each identity-before/sample/identity-after helper call is preceded by successful exclusive START persistence. The three fixed slots bind actual worker/target identity, exact argv/cwd/timeout and original helper request. Present partial or malformed custody cannot become not-started. The source-derived absent-slot interpretation is restricted to actual worker reaping and this exact persist-before-call order.

exposed_operation_groups at :308 reads those slots and original leases. Actual returned helper leader waits and status are required, with exact PID/requested-group/executable/cwd/uid/argv correspondence. Parent does not reap worker-owned operation children or rewrite unsafe original lease flags. The worker group and up to three exposed helper groups are separate from actual leader reaping.

The parent resource barrier at :452 to :471 now checks all exposed groups rather than only the worker group. A reaped worker cannot release an unresolved sample/identity group. Unknown custody or continued group presence after16attempts calls contain at :345, persists partial evidence and holds a non-daemon owner without further group probes/signals/log growth. This closes the previously cited group-only escape, but D1 shows that the same release invariant is still incomplete over parent file objects.

Ordinary group-observer children have actual returned waits and regular combined output, no capture pipes or separate-session request. Their wait and close failures stay errors. Later group absence can establish only later resource closure, not retroactive safe operation status. Original action/lease/log/capture failures are preserved and the diagnostic remains failed. Helper-internal child/FD and library scopes remain explicitly unobserved, not global completeness.

## Q238 source-only closure

At native_monitor.py:398 to :404, actual Popen return establishes worker_launch_return and its fixed120second deadline before native identity admission. A later error uses the remaining original budget at :415 to :420. It cannot authorize immediate TERM merely because a zero-time wait found the worker alive.

Manual signal eligibility at native_monitor.py:424 to :436 requires elapsed monotonic deadline, genuine actual Popen/positive PID/unreaped returncode, exact args and fixed entry/cwd provenance, unchanged real grant/runtime, authenticated current packet/entry, pinned interpreter and complete fresh native identity. Fresh PID/PPID/UID/PGID/birth/executable must match the initial identity and independently satisfy the expected interpreter/session domain. In particular a stable but wrong executable cannot pass by equality to an already wrong initial snapshot.

Only then may :437 send SIGTERM to the actual owned worker group. Actual send,20second returned wait and later resource closure remain separate facts. Mismatch permits no signal and keeps actual ownership/wait containment. No target signal, KILL, unknown group or security weakening is added. Original first error and saved traceback remain primary. These source paths close the cited Q238 defect, without any executed clock, identity, deadline or signal result.

## Complete composition and pending controls

The complete changed native monitor and its worker/cached-helper/runner flow were assessed with inherited-source correspondence. Authentic main helper remains the target's sole waiter. Observer reads actual target Popen fields and own helper frame/lease/journal, never target poll/wait/communicate or source/global/closure mutation. Native identity remains Darwin arm64-only source-qualified SDK ABI with explicit missing/refusal behavior. Actual ctypes/libproc layout and sampling permission remain unobserved.

Worker main thread invokes unchanged genuine helper, preserving its main-thread signal API. Sampling is fixed numeric PID,3seconds,5ms,-mayDie,-file with before/after target/worker identity and tool bindings. There is no process-name selection, UI, ptrace or permission weakening. Explicit OS observation authority is distinct from denied product Native/Cargo. The template authorizes no execution and requires Root to acknowledge fatal live-owner containment separately.

First-error/trace, helper action plus lease/raw failures, worker result persistence, original real FD qualification and bounded raw sample custody remain. No later record is treated as successful solely because it exists. D1 requires complete observer-file release qualification in addition to those preserved error paths.

OBSERVER-CONTROLS8.json contains24requirements only, SHA25658d45ed70b98c5f0eaf708f5461b2ff351ac30630df4c5da66a294e1c7dcd4af. It is not an executable carrier or actual proof. Real resource lifetimes require authentic owned processes/waits. Untrusted fact tests cannot become process receipts. Retain all resource/deadline/identity/provenance/first-error/FD/finalizer controls, adding D1's cross-attempt file-close discriminator. Independent executable carrier review, trusted initial preloader, exact finite grant, actual waits, frozen runtime and independent adoption remain mandatory before a real diagnostic.

Only C2-create is proposed, with target60seconds unchanged,19omissions and full20false. No passing C2, full20, Source application, provider, feature, product or final sprint gate follows. Original failed diagnostics and81byte unusable fragment remain historical and identify no cause.

Defects:1continued Q237. Smells:0. Nitpicks:0. No candidate syntax/AST/import/function, OS/ABI/libproc/sample/helper/process/control/Cargo/Native, actual Source2/Target2 or HOME operation was executed. Only read-only source/data/hash/stat/text assessment and this exclusive report write occurred. No source, grant, status, Git, cleanup or approval mutation occurred. Review ends here and returns canonical ownership.
