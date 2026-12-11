# F-X373, implementation microscope, pass 1

**Reviewed**: Actual working diff against claimed Base570b2265b59522d3de91f45cedb7d6d85c962144 on work/f-x373-codex. Three existing files,379 insertions and56 deletions. COMPLETE.patch is byte-identical to the actual working diff.

**Reviewer**: /root/contract_360_fresh, independent of implementation author ctx_terminal. I previously assessed the F373 design contract. I authored none of this implementation or its tests.

**Verdict**: 2 defects,0 smells,0 nitpicks. This pass does not authorize completion or preparation.

## Defects

### D1, a parent TERM during final persistence can be silently consumed

`scripts/sprint_workflow.py:4815`, `scripts/sprint_workflow.py:4821`, `scripts/sprint_workflow.py:4838`, `scripts/sprint_workflow.py:4688`.

Cleanup sets defer_term=True at4770. The installed handler then only sets term_pending. The last check of that flag is at4815, before final persist/fsync, descriptor close and output close. The handler remains installed until4838. A TERM delivered during any of those later operations sets term_pending after its last check. With an otherwise successful child and cleanup, pending_error stays None and4849 returns the ordinary result. The stop is lost even though the handler and mask are restored. The caller at5012 can continue executing subsequent cases after the parent requested interruption. This violates the approved pending-interruption behavior and HLD15's requirement to honor pending TERM after the primary boundary (`docs/hld/15-build-and-toolchain.md:1225`).

This is a static control-flow finding. A safe proposed discriminator is UNEXECUTED: use a completed mock child and valid identity/group observations, invoke the currently installed handler during the final persistence fsync, and require InterruptedError plus restoration of the original signal state. The current test injects interruption inside Popen (`scripts/test_sprint_workflow.py:13689`), before the earlier pending check. It does not exercise this finalization window. Reconcile the final pending check with restoring the handler so an interruption captured by this handler cannot escape reporting.

### D2, an identity-observer timeout is recorded as the case timeout

`scripts/sprint_workflow.py:4717`, `scripts/sprint_workflow.py:4756`, `scripts/sprint_workflow.py:4763`, `scripts/sprint_workflow.py:4697`.

The main try covers both the five-second ps identity observer and the actual child wait. Its exception handler classifies every subprocess.TimeoutExpired as the expected case timeout. Therefore a timeout from check_output at4717 sets timed_out=True and timeout_error even when the case deadline has not expired and the case wait has not been reached. retain_error then treats subsequent failures as secondary. The original observer exception is never raised at4845 because it was not stored in pending_error.

For a concrete static path, let the first identity observer raise its TimeoutExpired and let the already completed mock child be reaped by the finally wait. With no observed identity the result is unsafe, but the helper returns a timed_out result rather than the original observer exception. compatibility_execute at5017 replaces that cause with its unsafe-cleanup ValueError. If cleanup can qualify a still-running child, this same classification can enter cleanup before the actual case deadline. This contradicts the first-error and separate case-timeout contract.

The proposed safe mock discriminator is UNEXECUTED: raise one exact TimeoutExpired object from the first ps call under a longer case deadline, complete the finally wait, and assert that the observer error remains the primary failure rather than an expected case timeout. Existing timeout-observer-error coverage (`scripts/test_sprint_workflow.py:13678`, `scripts/test_sprint_workflow.py:13708`) exercises the opposite order, an actual child-wait timeout followed by an OSError from cleanup observation. Its valid classification does not cover an observer TimeoutExpired occurring first. Restrict expected timeout classification to the actual case-wait boundary.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Scope and evidence

Reviewed correctness, contract, exception/panic paths, tests, structure and the applicable documentation changes. OOXML/schema behavior is outside this workflow-only diff and unchanged. Inspected exclusive O_EXCL/O_NOFOLLOW creation, descriptor-only persistence, actual primary receipt ordering, caller mask refusal, fresh PID/PPID/UID/PGID/start checks, reaped-child refusal, TERM-only grace, finally waits, retained unsafe cleanup, report consumers and validators. No additional finding in those aspects beyond D1/D2. No new file, module, CLI route, product Source permission or quota was introduced.

The actual helper is95319b29ba674c52170d2e367723dc672de251c666d640c63c9f140562bab8c8, tests are a06bdb6a58eb937da11ca15f9054ea10cc5f480775e56714f028f59b106aee0c, and HLD15 is d42544069d731707bd880b6fc862e4da27f7828b54086f961f97804e9a0a983e. Each live file exactly matches the authoritative final packet file. The historical compatibility-process-fixed.py.txt excerpt was not used as final authority.

Independently compared the test methods using AST locations and original source slices:256 methods before and after, only the intended existing timeout method changed, other255 bodies byte-exact. Inspected its mock cases and actual-child assertions. Retained policy1 reports256 tests/2 skips in118.044s. Final policy2 reports256 tests/2 skips in106.965s. Final raw real-child observations show success exit0 without signals and timeout exit23 through the TERM sentinel with unblocked TERM, actual wait, group absence and safe cleanup. The ignored-TERM, observer and identity-fault cases are mocks. The earlier safe Base failure and timeout/cleanup-observer failure remain separate historical outcomes. These successes do not exercise D1/D2.

No tests, imports of the workflow module, probes, child processes under review, signals or runtime replays were executed by this reviewer. Proposed finding reproducers remain UNEXECUTED. Existing evidence is consumed from immutable logs and inspected assertions. Integrated policy, hosted/native acceptance, Word, bindings, SemVer, F286, hash49 and full sprint gates remain pending. No product or baseline change was made.

## Authentication and return

INPUTS.json SHA a459a652efc0ad643f959a6171a364df0f14defb06fb9a3148eeffeb686da55a. Independently streamed every listed file before and after review:5,112 files,141,554,654 bytes,0 mismatches on both passes. Worker HEAD and branch remained570b2265b59522d3de91f45cedb7d6d85c962144 and work/f-x373-codex. Only this designated review report was written. Review ended upon writing it. All review holds returned to Root. No remediation, preparation, commit or approval was performed.
