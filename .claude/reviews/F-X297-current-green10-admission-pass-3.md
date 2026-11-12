# F-X297, current-green10-admission, pass 3
**Reviewed**: /private/tmp/s961-f297-current-green-1/run-green.py, SHA256 2141e4ad5c1285c0ad4ea2c4fa9b3948855d5cf02e5735bc0b2450e9be723378 as read, 109 lines, unexecuted. The delta is PASS2_TO_PASS3.diff against run-green.pass2.py (SHA256 9a0c37a9c79ac20c628d528056037411df02aef5cebacb31dd58fdaf0952a578, identical to the pass 2 input). I confirmed that the supplied diff equals a fresh `diff` of the two files.
**Reviewer**: claude independent admission reviewer subagent
**Verdict**: 0 defects, 0 smells, 3 nitpicks

## Defects

None found.

## Smells

None found. S4 is resolved, as described under Not found.

## Nitpicks

N6 (retained, deliberate). run-green.py:60 still sets `LANG=C` and `LC_ALL=C` for runtime children. The coordinator accepts this as a deliberate choice.

N8 (new). The SIGTERM handler `_term` at run-green.py:24-25 raises at whatever bytecode is executing. A SIGTERM that lands inside `save()` (line 14, a non-atomic `write_text`) or inside `guard()` can therefore leave RESULTS.json or OUTCOMES.json truncated. The hook at line 22 then writes COMPLETE.json, so a failure is still recorded, but the partial file is not repaired. That partial file is never read as success: COMPLETE.json says `outer_exit 1` and the process exits nonzero.

The wrapper's signal identity is also lost. After the hook runs, CPython treats an unhandled KeyboardInterrupt as SIGINT and re-raises it, so the shell sees death by SIGINT even when the cause was SIGTERM. The recorded `stopped` text keeps `signal 15`. The pass 1 SIGINT path had the same truncation window.

N9 (new). GREEN_REQUEST.json is still only recorded at line 65 (4bea9225ccccb6a46f08eea00b377b0c530ce8dd6428d1ab5e9d208c0fc1d791 today), not asserted. The shape assertion at line 57 would accept a different set of five distinct names. ADMISSION.json keeps the hash, so a later reader can still detect any substitution.

## Not found

- **S4 resolved.** Lines 52-54 assert three hashes. I hashed the real files read-only, and today each matches its pinned constant:
  - CURRENT_SOURCE.json: a446be5cbbeb850f18d1dbd656c48b99d3782ace3fe9ce2af9322960b18af6bb
  - CHECK0 run.py: 36159c9e437eeb06d6c0a6b639e8497fbbd3a799dfdefabf24e58bce9a056a93
  - INPUTS.json: e7ae5baf4d6b82cbcdc0a64e897546cbfd019193eeac86c5f2316e90ab8ff950

  The asserts run before the first guard, `tmp` creation and spawn, so a mismatch reaches the hook with `outer_exit 1` and nothing executes. The pinned run.py hash also fixes the map path that CHECK0 guarded. With RESULT.json's true guards and the map file's 23:31:24 mtime, which is earlier than CHECK0, the remaining gap is only that CHECK0 itself never recorded the map hash, and no later controller can close it.
- **Load-then-hash ordering is harmless.** Lines 5-7 parse the files before lines 52-54 hash them, so a swap between those two reads is theoretically possible. The per-child source guard compares the live tree against the in-memory map, so a swapped map could not admit a different source tree without also matching every row.
- **N3 resolved.** Line 16 now rejects a symlinked leaf file, matching the predecessor's rule.
- **N7 resolved, and the signal changes are correct.**
  - **Handler placement.** `_term` is installed in the main thread, so it runs inside the main-thread `waitpid` that `child.wait()` uses. Under PEP 475 the handler's exception propagates out of the wait instead of retrying.
  - **Grace wait.** A first SIGTERM or SIGINT reaches the line 34 branch, which sends SIGTERM to the child's own session group. The controller sits in a different group, so it does not signal itself.
  - **SIGKILL escalation.** A second signal or a timeout during the 30 second grace wait is now caught by `except BaseException` at line 38, which sends SIGKILL to the group if the child is still alive (line 39) and then reaps it (line 40). The `finally` at line 43 records the wait exit whenever reaping happened.
  - **Remaining signals.** SIGKILL to the controller cannot be handled, so orphaning on that remains, as it must.
- **No new route to success.** The delta touches only the preflight checks, the guard, the signal handling and the kill path. The ten-pass gate at lines 98-102 of pass 2 (now 105-109) is unchanged, as are the per-case stop, the artifact identity, `fresh: false`, old-hash rejection, the retained-copy hash and the membership checks. No new file is written outside the controller directory.
