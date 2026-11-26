# F-X395 naming controller independent review, GLM pass 1

Reviewer: GLM B, fresh independent session ses_de7d27692ffe7Er5tMZEmEbKsE, host opencode, model dgx/GLM-5.3-Flash-EXL3. This reviewer authored none of the product, controller, request or tests. Review mode only. No file outside this report was written. No controller, test or product source was imported, executed or modified. No Cargo, target, saved binary, process query, network or git mutation occurred.

## 1. Scope and evidence custody

All evidence was read from the bounded review input `.claude/scratch/F-X395-controller-review-input1-20261126/` (11 ordinary members). Per the coordinator direction, member authentication is attributed to INT and was not repeated. ROOT-PROVENANCE.json maps every copy to its original. Source file citations below use the copied file names with the original author packet paths noted once here:

- CONTROLLER.py copied unchanged from `.claude/scratch/F-X395-naming-controller-successor1-20261126/CONTROLLER.py`
- TESTS.py copied unchanged from the same author packet
- REQUEST-CORRECTED.json, same author packet
- CONTRACT-EXCERPT.md is the complete governing plan section Q1042 through Q1048 at original plan lines 1066 through 1100 of `.claude/plans/F-X395-design.md`
- SOURCE-ASSERTIONS.json holds the two actual product test bodies with whole-file pins

Cross-check performed as reading, not re-hashing: the whole-file SHA-256 values in SOURCE-ASSERTIONS.json (a543d665 for paragraph_properties.rs at 197487 bytes, d2c21fe5 for run_properties.rs at 190827 bytes) equal the corresponding fixed image identities in REQUEST-CORRECTED.json lines 60 and 65. The two selectors in REQUEST-CORRECTED.json lines 37 to 40 are identical to CANONICAL-REQUEST.json lines 4 to 7, and the eight fixed selectors at lines 41 to 50 match CANONICAL-REQUEST.json lines 8 to 17. Cargo, check, build, catalogue and body flag vectors in REQUEST-CORRECTED.json lines 20 to 36 match the canonical grant values. The excerpt contains no Q1047 section, consistent with the plan jumping Q1046 to Q1048.

Honest runtime scope: PURE-TEST-ACTUAL.json records 11 pure fixture tests passing with zero resource warnings, run by the author's GLM session with a mock launcher and no product execution. Those mock results prove nothing about actual OLD2 or FIXED8 product runtime. The controller remains UNRUN against the real worker. Real execution, INT admission, the new concrete grant, full-feature scope and integration verification all remain pending debt and are restated in section 6.

## 2. Contract conformance summary

| Ruling | Requirement | Result |
| --- | --- | --- |
| Q1042 | bytes plus sha256 for every source26 and config5 member per stage map | Implemented, CONTROLLER.py:165-194. One finding on map-file identity, F2 |
| Q1043 | fail closed PRE, prerequisite stops, whole-image finally restore on every exit | Implemented for PRE, staging and restore. Findings F1 and F6 |
| Q1043 and task | genuine semantic admission, no generic panic credit including inside the exact selector | Only partially implemented, defect F5 |
| Q1044 | one constructed child env, unchanged, projected into receipts | Implemented, CONTROLLER.py:117-159, 270-273, 279-290 |
| Q1045 | no target filesystem operation, text-only provenance | Implemented, CONTROLLER.py:270-273, 346-369. No isdir, listdir, glob, stat or hash under target anywhere in the file |
| Q1046 | immutable exclusive attempt and receipts, truthful accounting | Implemented for attempts, CONTROLLER.py:77-85, 242-264, 331-335. One accounting defect N6 promoted to F4 below |
| Q1048 | owned accounting only, every child waited | Implemented, CONTROLLER.py:270-273 uses subprocess.run which waits. The docstring at CONTROLLER.py:38 names the forbidden tools as refused, and no executable process query exists in the code |
| Request | OLD2 and FIXED8 as granted, never downgraded to the older FIXED2 | Conforms, see section 1 cross-check |

## 3. Findings, defects

### F1. A false restoration verdict does not stop the FIXED phase

- Copied citation: CONTROLLER.py:469-482
- Original: `.claude/scratch/F-X395-naming-controller-successor1-20261126/CONTROLLER.py`, same lines
- Contract: CONTRACT-EXCERPT.md Q1043, "Verify all26 and config5 after restoration and before releasing the lane", and the docstring at CONTROLLER.py:14-15
- Consequence: the finally block at lines 472-480 computes `restoration_verified`, and if restoration raises Refused or the fresh guard read mismatches, the batch is in a state the controller itself declared unrestored or unverified. Line 481 then consults only `old.get("qualified")` and launches `run_fixed_stage` without consulting `restoration_verified`. The FIXED stage does recheck the FIXED map at lines 543-551, so a persisting byte mismatch would be caught there, but the phase gate is wrong: a restoration verdict of false must stop the phase on its own, not rely on a later fresh read happening to succeed. The stage-control record and the phase sequencing contradict the verified-then-proceed lifecycle the ruling adopts.
- Recommendation: before line 482, refuse the FIXED phase unless `result["restoration_verified"]` is true, recording a stopped frontier. This is a controller change requiring a new author pass, not a fix inside this review.

### F2. Requested stage-map identities are never verified

- Copied citations: CONTROLLER.py:165-186 and REQUEST-CORRECTED.json:51-55
- Original: `.claude/scratch/F-X395-naming-controller-successor1-20261126/CONTROLLER.py` and REQUEST-CORRECTED.json
- Contract: CONTRACT-EXCERPT.md Q1042, guards "selected together by stage" from the sealed proposal packet, and Q1046, guards "bind the admitted controller identity"
- Consequence: REQUEST-CORRECTED.json pins SHA-256 identities for PROPOSED26-OLD.json, PROPOSED26-FIXED.json and CONFIG.json, but `verify_map` opens each map by name and trusts its contents without comparing its own bytes to the pinned SHA. Any substitution or corruption of a map file inside the packet silently redefines what the whole batch accepts as source26 or config5, because every guard, restoration decision and admission gate derives from these files. The original Q1042 failure was exactly a guard-data integrity failure, so leaving the guard inputs themselves unbound repeats the class of defect the ruling was written to close.
- Recommendation: hash each map file once at batch start and refuse to proceed on mismatch with `req["stage_maps"]`.

### F3. POST guard results are recorded but never enforced

- Copied citations: CONTROLLER.py:305-316 (post guard computed), 329 and 537-539, 575-577 (only exit code gates continuation)
- Original: `.claude/scratch/F-X395-naming-controller-successor1-20261126/CONTROLLER.py`, same lines
- Contract: CONTRACT-EXCERPT.md Q1042 records the original failure as pre_source_exact false and post_source_exact false with compiler exit zero, and Q1043 requires stopping dependents on failed guards
- Consequence: a command that exits 0 while a guarded source or config member no longer matches afterward produces `post_source_exact` or `post_config_exact` false in its receipt, yet `run_command` returns success and the stage continues, and the stage can reach `qualified: true` with a recorded post-guard failure. The batch then claims qualified over a state the controller itself proved changed mid-batch. This is the precise shape of the stopped attempt's failure mode reintroduced as a non-blocking observation.
- Recommendation: treat a failed post guard as a frontier stop for dependents and deny stage qualification, while keeping the launch receipt.

### F4. A FIXED-stage exception loses the RESULT record of an immutable attempt

- Copied citations: CONTROLLER.py:482, 486-489, and Q1046 immutable attempt and Q1048 truthful accounting requirements in CONTRACT-EXCERPT.md
- Consequence: an unexpected exception inside `run_fixed_stage`, for example OSError from `read_stdout` at CONTROLLER.py:341-344, propagates out of `run_batch` past the RESULT write at lines 486-489, leaving an attempt directory without its result record. Under Q1046 the attempt is immutable and exclusive, so the missing record can never be regenerated, and under Q1048 the final owned-command and restoration accounting for that batch is never written. The OLD finally at lines 469-480 does not cover the FIXED stage. No source swap occurs in FIXED, so restoration itself is not implicated, but the truthful final record is lost.
- Recommendation: wrap the fixed phase in the same fail-closed pattern so the batch always writes RESULT.json with the actual accounting and the error recorded.

### F5. Semantic RED admission accepts selector name plus exit 101 alone, and admits a panic inside the exact selector

- Copied citations: CONTROLLER.py:375-399, author disclosure at CONTROLLER.py:378-382 and AUTHOR-HANDOVER.md item 1
- Contract: the task requirement that a generic panic inside that exact test earns no RED credit, and Q1043's demand for genuine semantic admission before FIXED credit
- Consequence: `admit_red` requires exit 101, no compile-error text, the exact selector in the FAILED lines and in the failures block. Two admission shapes remain wrongly accepted. First, a run where the exact selector panics mid-test, for example an unwrap on a fixture path, produces exactly that shape and is admitted as a semantic RED, which the task explicitly forbids. Second, admission never consults the actual source-backed assertion premises at all. SOURCE-ASSERTIONS.json proves the real bodies carry concrete semantic assertions such as the qualified value check and foreign-shadow placement at the paragraph selector and the marker, duplicate and owner checks at the run selector. The controller cannot distinguish a RED earned by those premises from a RED earned by any other panic inside the same test. The author's docstring defers the deeper definition to INT, but the requirement is binding and cannot be waived by that admission question.
- Recommendation: the corrected controller must require the failure excerpt to evidence the actual source-backed assertion premises for the selector and must reject a generic panic message attached to the same selector. The excerpt retention at CONTROLLER.py:382 and 529 preserves the raw material this check needs.

### F6. In-place staging can leave a variable file in unknown bytes, breaking the required every-exit restoration

- Copied citations: CONTROLLER.py:200-236, refusal path at 208-212
- Contract: Q1043, "restores both complete FIXED images in a finally path on every OLD-stage exit"
- Consequence: `swap_variable` writes the worker file in place with "wb" at line 217. An interruption between truncate and full write leaves bytes that are neither known image, so the finally restoration raises Refused and the tree stays damaged. The batch correctly fails closed and stays unqualified, but the required property is stronger than refusing to overwrite unknown bytes: the whole-image restoration on every exit must actually be achievable from the controller's own known images. In-place truncation defeats that, since the damaged bytes can no longer be swapped by any known-image path, and the attempt ends with a live source state the governing lifecycle cannot restore.
- Recommendation: stage through a temporary sibling and replace only after the new bytes verify against the target image, so every restoration path can always reach the known FIXED bytes and no unknown state is ever observable at the worker path.

## 4. Findings, smells

### F7. No test covers a post-guard mutation or a finally-path restoration failure

- Citations: TESTS.py:211-359. Findings F1, F3 and F6 all describe paths with no test coverage. Every existing case operates through exit codes and the start baseline. The restoration failure branch at CONTROLLER.py:478-480 is never exercised, so `restoration_verified: false` behavior is untested, and no fixture creates a mid-batch post-guard mismatch with exit 0.
- Recommendation: add pure fixture cases for a post-guard mutation with exit 0, for a restoration failure after a qualified OLD stage, and for the F1 phase gate once implemented.

### F8. No test covers a panic inside the exact selector or assertion-premises admission

- Citations: TESTS.py:63-70, 276-283
- `panic_stdout` fails a different test `pkg::other`. Both admitted-panic shapes of F5, a generic panic attached to the exact selector and an admission grounded in the actual assertion premises, have no fixture. A corrected frontier needs tests asserting that the same-selector panic is refused and that a premise-backed excerpt is admitted.

## 5. Findings, nitpicks

### F9. MockResult is dead code in the controller file

- Citation: CONTROLLER.py:88-94
- TESTS.py uses `mock.Mock` results (TESTS.py:42) and never imports MockResult. It adds a reader-facing case with no consumer. Recommendation: remove it in the next author pass.

## 6. Runtime and admission debt, preserved not deferred away

1. The controller is UNRUN against the real worker. No actual OLD2 or FIXED8 product runtime exists. The 11 passing pure tests (PURE-TEST-ACTUAL.json) are mock-launcher results and do not prove product behavior.
2. INT admission of the controller, the REQUEST-CORRECTED.json identity, the attempt_dir_base location and the OLD frontier depth (F5) are all pending. Defects F1 through F6 require a corrected controller before admission.
3. The new concrete execution grant, the actual run, scoped verification, integration and final full-feature verification are all future debt and remain outside this review.
4. The stopped custody attempt stays unqualified and immutable per Q1046 and REQUEST-CORRECTED.json lines 14 to 19.

## 7. Verdict

The controller is a substantial and mostly faithful implementation of Q1042 through Q1048 with correct fail-closed PRE guards, exclusive immutable attempts, one honest child environment, text-only provenance, owned accounting and a real finally restoration. It is not admissible as written. The six defects each contradict an explicit requirement of the governing section or the task: the phase gate after a false restoration verdict, the integrity of the guard inputs, the unenforced post guard, the loss of the immutable attempt's result record on a FIXED-stage exception, the admission of a generic panic inside the exact selector without any source-backed assertion premises, and staging that can make the required every-exit restoration impossible. A corrected controller pass resolving all six to zero, the two test-coverage smells and the one nit should precede any request for real execution admission.

Report ends. Findings total 9 (6 defects F1 to F6, 2 smells F7 and F8, 1 nitpick F9). No source, test, request or fixture file was modified by this review.
