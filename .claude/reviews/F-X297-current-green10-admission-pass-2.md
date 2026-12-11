# F-X297, current-green10-admission, pass 2
**Reviewed**: /private/tmp/s961-f297-current-green-1/run-green.py, SHA256 9a0c37a9c79ac20c628d528056037411df02aef5cebacb31dd58fdaf0952a578 as read, 102 lines, unexecuted. Delta read from PASS1_TO_PASS2.diff against run-green.pass1.py (SHA256 dd878421c27329de865d222e87025bf6bd0f9710a17833a5389ba34b91a8607c, identical to the pass 1 input)
**Reviewer**: claude independent admission reviewer subagent
**Verdict**: 0 defects, 1 smell, 3 nitpicks

I checked the new preflight assertions read-only against the real inputs, not by running the controller.
- RESULT.json has pid 89327, exit 0, and all before and after guards true.
- `C['argv'] == [A['cargo']] + G['check'][1:]` evaluates True.
- Both request lists hold five distinct names.
- The CHECK0 env equals this controller's env key for key, TMPDIR included, because both controllers point TMPDIR at their own `tmp` directory.
- The target dir resolves to itself, and the old Native artifact path is `is_relative_to` the resolved target.
- `Path.is_relative_to` exists in every reachable interpreter, Homebrew 3.14.7 and /usr/bin 3.9.6.

## Defects

None found.

## Smells

S4 (partially resolved, retained). run-green.py:46-49 now proves the CHECK0 receipt. Line 49 binds the argv to the request, and lines 59-60 record the hashes of INPUTS.json, the controller and RESULT.json. Some gaps remain:
- **Map binding is weak.** The tie between CHECK0 and the current map is still only the path substring test on run.py at line 49. Neither RESULT.json nor this controller holds the a446be5c map hash as an expected constant, so the ADMISSION string at line 56 is still not asserted. A rewrite of CURRENT_SOURCE.json between 23:42 and now would go undetected. It was last modified at 23:31:24, and today it hashes to a446be5cbbeb850f18d1dbd656c48b99d3782ace3fe9ce2af9322960b18af6bb.
- **check run.py is not pinned.** Its hash (36159c9e437eeb06d6c0a6b639e8497fbbd3a799dfdefabf24e58bce9a056a93 today) is neither recorded nor compared.
- **Hashes are recorded, not enforced.** The controller and input hashes are recorded once and never compared or re-guarded, so the run cannot detect a change to them during the run.

The residual is evidentiary, not behavioural. Every child's before and after guards still bind the live source to the map content.

## Nitpicks

N3 (retained). run-green.py:15 still accepts symlinked source files, because `is_file()` follows links.

N6 (retained). run-green.py:53 still sets `LANG=C` and `LC_ALL=C` for runtime children, which only the compile precedent used. As found in pass 1, the binding tests' only embedded Python is unaffected by this.

N7 (new). run-green.py:32-36 handles a single interrupt, but a second KeyboardInterrupt during the 30 second `wait(timeout=30)` skips the SIGKILL branch and leaves the child session running. The same is true of a SIGTERM delivered to the controller itself, since Python then dies with no handler and `start_new_session=True` detaches the children. Both precedents share the second gap.

## Not found

- **S1 resolved.** Line 98 now requires `len(outcomes) == 10` and every `pass`, as well as final guards. Line 102 makes the process exit 1 whenever `outer_exit` is 1. The final COMPLETE.json write at line 99 is the last statement before that exit, so no later exception can overwrite it.
- **S2 resolved.**
  - **Shutdown.** Lines 33-36 add SIGTERM, then a 30 second bounded wait, then SIGKILL.
  - **Exception record.** The excepthook at lines 20-22 now records every uncaught exception, including a `Popen` failure at line 28 and a `FileNotFoundError` from `guard()` at lines 24 and 41, as COMPLETE.json with `outer_exit 1` before the default traceback.
  - **No clobbering.** The hook cannot overwrite a `stop()` record, because `stop()` raises SystemExit and CPython never routes SystemExit through `sys.excepthook`.
  - **Exit status.** An uncaught KeyboardInterrupt does go through the hook, and the process still ends nonzero.
- **stop() inside run() (line 26) is safe.** It runs after the attempted row is saved and before any file is opened or child spawned. Nothing in `run()` catches SystemExit at that point, so the exit is clean and the row keeps its false `before` map.
- **S3 resolved.** Line 24 computes a before guard per child, and line 26 stops on failure. Line 80 now also requires the list after guard.
- **S5 resolved.** Line 72 rejects an executable outside the resolved target, and line 76 stops unless the retained copy hashes to `h`. Cases and membership both use that verified copy (lines 79 and 89).
- **Relaxed pass predicate (line 91) is sound.**
  - **What the test requires.** It requires exit 0, the `test {name} ... ` start line and the one-passed, zero-failed, zero-ignored summary.
  - **Why only the named test can count.** `--exact` plus unique membership (line 84) means the binary runs only the named test, so one passed can only be that test.
  - **Prefixes.** The trailing ` ... ` stops a prefix name from matching a longer one.
  - **Ignored tests.** An ignored test reports zero passed, so it fails the predicate.
  - **Stdout interleaving.** With `--test-threads=1`, libtest prints the start line before running the test, so stdout output can no longer cause a false stop. This resolves N1.
- **N2, N4 and N5 resolved.** Line 50 checks the request shape, the vacuous `G['check'][1]` assertion is gone, and line 40 records stdout and stderr SHA256 for every child that completes normally.
- **No success without 10 genuine passes.** The case loop stops on the first failed case or guard (line 96). The final gate (line 98) re-requires ten passes. The pass 1 artifact selection, `fresh: false` requirement and old-hash rejection still apply unchanged at lines 67-74.
- **No new writes outside the controller directory.** The hook and the new receipts write only into the controller's own directory.
