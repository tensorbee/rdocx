# F-X377 contract review pass 2

**Mode**: independent design contract review, read-only
**Verdict**: 0 defects, 0 smells, 0 nitpicks
**Recommendation**: contract ready for INT approval

Reviewed the sole revised draft `.claude/plans/F-X377-design.md`, SHA256 `acba4c64a01d61d774643c5564c1c1dd476fe0745cb08ecc91dadd234550030b`. Reauthenticated its preserved pass1 snapshot as SHA256 `420ce9e9e5a1563a1fef6e468ad26ec83b5b0495d11751ad80eeb13010d5e174` and compared all changed hunks. The changes are confined to D1 launch ordering, its A377-7/C5 proving cases, test-plan mapping, prospective Q113/Q114 adoption and revision disclosure. The remaining contract and its evidence boundaries were rechecked against pass1's canonical workflow and source assessment. I did not author either plan revision.

## Defects

0 defects. Pass1 D1 is resolved at `.claude/plans/F-X377-design.md:33` through `:35`. The plan now enters the actual finally-wait scope and preserves original signal state before launch, installs active parent TERM deferral before Popen, keeps the child's TERM mask unblocked, and retains the actual returned child/PID and observer registry entry before honoring a stop. It requires actual launch persistence to succeed or retain its exact failure before draining pending interruption. Earlier persistence failure remains primary and a later stop remains evidence. Finally wait and signal restoration cannot be bypassed by those stop boundaries.

A377-7 at `.claude/plans/F-X377-design.md:104` and C5 at `:114` cover callbacks from the Popen provider immediately before child return and from first postlaunch persistence, with success and persistence-failure variants. They distinguish the faulty after-launch handler order, premature stop raise, lost child object, replaced first exception and missing finally wait. This closes the actual contract gap without changing workload signal ownership or adding an observation framework.

## Smells

0 smells. One fixed executable controller-local example in existing guidance, exercised through the existing policy-test method, remains the bounded mechanism. Its concrete consumers, live unreaped-observer registry, first-error and supplemental-error handling, actual waits and no-signal authority are explicit. No shipping module/API/file or altered compatibility helper is introduced.

## Nitpicks

0 nitpicks.

## Acceptance and remaining work

The reviewed contract retains the correct distinction between actual later setuid ps evidence and the missing rejected tuples from historical failed leases. It does not infer original causal tuples, races or retrospective collection success. Five-second initial wait and20-second final allowance, bounded interpretation of retained output, conservative PID/PGID absence, missing self-row disclosure, and separate target-idle/lock/cleanup proofs remain intact. No observation row grants signal authority.

Prospective adoption of Q113/Q114 is explicitly an INT decision under the standing ruling. The plan remains draft and this review does not change its status or authorize execution. Actual Base RED/candidate GREEN, controlled fault sensitivity, one approved source-bound Darwin observation, unchanged helper/frozen-evidence authentication, policy256tests/2skips, generated-adapter/prose gates, independent implementation review and future controller-specific review/lease remain due. Full sprint and product acceptance are unchanged.

Only this review report was written. No source, plan, status, historical evidence or other file was changed. No probe, observer, test, Cargo, policy suite, cleanup or remediation was performed. Review pass ended.
