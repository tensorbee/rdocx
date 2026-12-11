# F-X387 observer controls proposal1 source pass1

Verdict:4defects, Q-S961-INT-239/240/241/242. Smells:0. Nitpicks:0. Every unit, OS tier, candidate/helper/ABI and actual diagnostic remains UNEXECUTED. Known Source8 Q237 RED is honestly retained and is not itself a new carrier finding.

## Independence and authenticated scope

The executable observer carrier was authored by f386 in a separate ended phase. This reviewer is its nonauthor. This reviewer authored inherited native7 and cannot independently reapprove that base. Independent native7 review85479ca44a181141f24a6fd520ea5705bf70dc732822fd4268d8a33c9518d550, with its inherited controls5 limit, remains separate authority. Native8 source review28ee0213b97b08227bda29db66964d83b0558603839f892876bb222f4b339127 retains continued Q237 and source-only Q238 closure. None is current execution credit.

Read /private/tmp/s961-f387-native-observer-controls-proposal1/HANDOVER.md first, SHA2563f7609f0cda20fcffdf6061b0f7de6dcf3f3a42245be8731fc9b5240d5fd5d83. Manifest SHA2564ed346cbb16bd691aa34de0cff12a6a5758ead32ad34e207037249a30cdafb0c. Authenticated all1492regular payloads,16888161bytes, exact hash/size/full mode/mtime, single-link status, complete membership and no aliases, with zero discrepancy. All1471specifically named candidate8 physical objects including its original manifest remain exact.

Current carrier.py isb2e3caf2479fd2a420857d23eb87750f19f51fd53d6f5e51e353c581e25478a9,33333bytes. ADMIT.py isd61e4048eea75b2ac0a66e7f2559365511e33c7f59312ced7e70336eff617b44,5215bytes. Preserved native8 monitor ise2a0f13f75de289c5a490f39ccd69283d8170151f8f9a679f44b0588beec5f25 and authentic helper is4c2abde20ad682f71e0cace3062b99db1d5ac64e8caa0489bc040d1a768e5e7a. The24literal requirement objects match candidate8 exactly. Root must still independently admit actual source/tool/runtime/grant inputs before any loading.

## D1, Q239, wrong-executable control does not reach the intended signal boundary

At /private/tmp/s961-f387-native-observer-controls-proposal1/carrier.py:103 to :105, O11 returns a wrong executable for the initial worker identity. Native8 therefore refuses initial worker admission. However UnitPopen.wait at carrier.py:131 to :136 keeps a worker alive through its budget only for O10/O12/O13. O11 falls through to immediate return0.

Consequently O11 does not keep an actual unit worker model alive until the manual cleanup deadline and fresh expected-interpreter check. Its eventual containment is caused by the initial wrong identity and later resource admission. The assertion at carrier.py:198 checks no signal, but cannot discriminate a missing expected-executable guard at the fresh signal boundary, because that boundary is never reached. The required O11 trigger is a stable fresh identity outside the expected pinned interpreter domain, not merely initial rejection followed by a reaped fake worker.

Recommendation adopted by Root: make this explicitly untrusted worker schedule remain unreaped through the original deadline after the initial admission error, so the actual candidate cleanup reaches its fresh expected-domain decision. Require an observable exact deadline/ownership frontier and no signal for the stable wrong executable, without permitting a different early rejection to supply credit. Add a discriminator that would fail if the fresh expected-interpreter condition were removed. Preserve no actual OS/process claims and the separate initial-admission control.

## D2, Q240, later custody error retention is not asserted

At /private/tmp/s961-f387-native-observer-controls-proposal1/carrier.py:240 to :265, O14/O19 raise genuine declared early E and later lease-custody R exception objects in the test process when later executed. The assertion at :283 checks only E identity and its origin traceback. It never verifies that R was actually reached and retained by the real candidate keep path or that the candidate-produced WORKER-RESULT supplemental still contains R's phase/type/message/trace.

A candidate mutation dropping the later custody capture can retain E and still satisfy these checks. Thus these recipes cannot supply their promised later-error-retention discriminator merely because they inject R in the API model. This is a source-derived missing assertion, not an executed fault result.

Recommendation adopted by Root: witness the actual scoped keep-call receiving R and its original traceback, then inspect the existing source-produced WORKER-RESULT operation.actual_errors representation for the exact corresponding supplemental phase/type/message/trace. Keep actual unit R object/trace provenance distinct from the JSON serialized evidence. Do not add a fabricated raw-R field, rewrite the candidate or substitute a fake keep result. Deleting the later source-produced entry must fail even while E stays primary. Preserve first E/object/saved traceback and fatal outcome. This is distinct from campaign-owner ordering in D4.

## D3, Q241, OS-tier file resources can outlive its release barrier

At /private/tmp/s961-f387-native-observer-controls-proposal1/carrier.py:339, the real OS tier opens the sample as a Python file object outside both REAL_FDS and the candidate's explicit OS-open registry. A real context-manager close failure is caught as first error at :344. The later resource check at :372 to :373 can still find both registries empty and set resource_ok true, because it checks neither this sample file object nor its returned close disposition.

The source may therefore write OS-TIER-RESULT and raise an error while the original sample file close remains unqualified. Error status does not satisfy the protocol's required live-owner containment for unknown file closure. The first error traceback can retain that object. No real file close was executed during this assessment.

A second manifestation is the required final OS-TIER-RESULT write at carrier.py:386 to :390, after resource_ok has already been decided. If that write's real close fails, real_record retains its descriptor in REAL_FDS, but this path only records the error and exits. It does not re-enter OS-tier containment. A final post-barrier file/record operation cannot escape the same ownership invariant.

Recommendation adopted by Root: track every actual OS-tier Python file object and exclusive record descriptor with real close dispositions. Requalify the complete registry after all required final writes and before returning or releasing the actual owner. Failed sample-reader close, final-record close or any unresolved owned file must remain fatal contained work, never inferred closed from process exit, a good census or an empty unrelated registry. Exercise genuine sample-file and final-record close faults with actual first/supplemental preservation and no final release. This is a distinct carrier consumer from native monitor Q237, with the same causal ownership pattern.

## D4, Q242, result persistence can replace the earlier actual unit error

At /private/tmp/s961-f387-native-observer-controls-proposal1/carrier.py:424, an actual unit failure E and saved traceback are stored as problem/problem_tb. The required result construction and real_record call at :430 to :432 occur before keep(problem,...) at :434.

If that required result write/fsync/close raises a later F, control jumps to the outer handler at :442 to :443 while the campaign owner has not admitted E. F becomes first, and the actual E object/saved traceback are not propagated through that owner. Known O03 RED E followed by required result persistence F is a concrete source counterexample. Storing E in a local or possibly partial result does not preserve actual first-cause propagation.

Recommendation adopted by Root: capture E and its saved traceback into the shared campaign owner immediately, before every required document, validation, qualification or persistence stage. Protect those later stages and retain actual later F as fatal supplemental while propagating original E/object/trace. Reassess all carrier stages sharing the owner, not only the example write. Add genuine E plus real record write/close F discriminators, including finalization/persistence stages. Q231 is the historical related pattern, while this is a separately registered observer-carrier consumer.

## Full admission and control composition

Complete ADMIT.py, carrier.py, all24requirements, protocol, grant template, source coupling and exact candidate8 call paths were read. ADMIT uses root-first no-follow directory/regular-leaf descriptors, full immutable input snapshots, bounded reads and actual close tracking. It authenticates exact cached whole source/control/helper bytes before their loaders. Complete membership remains a required independently retained trusted Root preflight, not a claim that the consumer itself enumerates it. The later guard rechecks exact members, grant/runtime/Python and actual preloader FD emptiness.

Unit recipes invoke actual immutable source callables under declared API/input seams. ParentMonitor.run is called directly without starting a real monitor/worker thread or process. Fake PIDs, native identities, clocks, groups, file operations, signals and waits are explicitly UNTRUSTED unit data. Real target wait, OS/libproc/sample and actual helper supervision cannot be inferred from those fields. The original function bodies are not rewritten.

Worker recipes execute the exact cached helper in a separate module context with only its supervisor API deliberately replaced as a unit boundary. This supplies no unchanged-helper execution or actual process receipt credit. Temporary bindings restore before satisfied result admission. The actual carrier's exclusive writer has its own real-close roster, separate from fake FD sentinels and source outcome models. D2/D4 identify incomplete assertions and primary aggregation around that declared mechanism, not permission to remove restoration or FD gates.

O03 honestly asserts containment after the known first group-log close failure and later successful census. Native8 is known not to satisfy that invariant. Its expected RED remains BLOCKED and cannot become a passing source verdict, all24proof or excuse to run the OS tier. All24individual outcome slots and explicit no-OS/no-Root/no-full20 scopes remain. A Source9 successor needs substantive retargeting and another review, not new labels over Source8 results.

The actual OS tier is separately permission-gated and false by default. Any unit failure blocks it. Its proposed owned ordinary Python fixture, exact numeric3second/5ms sample, actual native identity, genuine helper wait/lease and original raw artifact are distinct from original C2. No product Native/Cargo/application/provider/full20 permission is granted. Actual ABI/permission/tool/loader/source/runtime/wait/closure facts require fresh Root admission and independent actual review. D3 blocks its current resource-lifetime qualification even after hypothetical unit success.

## Limits and handback

Defects:4, Q239/Q240/Q241/Q242. Smells:0. Nitpicks:0. No candidate parsing/AST/import/function, unit/control, actual OS/ABI/libproc/sample/helper/process, Cargo/Native, actual Source2/Target2 or HOME operation was performed. Only read-only source/data/hash/stat assessment and this exclusive report write occurred. No source, grant, status, Git, cleanup, approval or proof was changed. Native8 and this carrier stay immutable, all execution and actual C2/full20/final sprint acceptance remain pending. Review ends here and returns canonical ownership.
