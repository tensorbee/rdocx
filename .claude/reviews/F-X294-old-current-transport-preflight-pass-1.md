# F-X294 old3/current14 transport review, pass 1

Actual independent reviewer Root. Author scope_successor_design_review. Review-only controller audit, no source changes, compiler or runtime.

Verdict: 1 defect, 0 smells, 0 nitpicks.

## D294-T1, actual child outcome is journaled after enrichment

/private/tmp/s961-f294-local-preparation-1/run-local.py:142 assigns the actual wait exit only in memory. Lines145 to149 then perform timestamp, flush and fsync before line151 saves the receipt. An exception in those steps prevents that child's completed exit from reaching CHILDREN.json at the promised before-enrichment boundary. The outer failure handler may recover the in-memory row, but that is a different fallible path and does not implement the declared ordering.

Save the actual completed child/PID/argv/wait-exit/raw paths immediately after assignment, before timestamp and stream enrichment. Keep later durable flushes and postguards, without changing source subjects, cases, expected outcomes or compiler/runtime settings. This is a transport source finding, not an observed lost receipt or product failure.

## Unaffected categories

Zero additional correctness, structure, custody, privacy or coverage findings. Both full maps and actual successful CHECK2 evidence are pinned. Two fresh actual producers and lists bind old3/current14 exact cases. Old semantic markers, intended message, source panic location and single unignored failed result discriminate work RED from setup errors. Current cases require one actual PASS plus selected markers. Old emitted-path retirement is explicit only after old outcomes, with retained old executable guarded. No CHECK repeat, timing or public/final qualification is scheduled. All12 manifest members authenticate. Actual source/control/runtime outcomes remain pending.

End review and return control before normal remediation.
