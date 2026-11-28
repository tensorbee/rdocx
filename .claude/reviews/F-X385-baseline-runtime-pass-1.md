# F-X385 baseline runtime pass 1

**Verdict**: 1 test defect, 0 smells, 0 nitpicks. No semantic RED or qualified input premise.

## Actual scope and identity

Independent assessment of the tests-only R1 source and its actual first qualification attempt. Read source HANDOVER first, REQUEST, the complete inserted test and approved contract. Independently authenticated all17 source payloads under worker `.claude/scratch/F-X385-R1-tests1-20261128`, manifest `6cf39992b652afeb32010fc643e6a8861491a88daf8781815140f9d9fe17c12c`, with no discrepancy. Source comparison hash is `5e3abd05f5700eea22ead33c601cfd9a4593362471e9ecd80453b2421c9d1f87`. Production and earlier tests remain the frozen F390 source66f5.

Actual runtime is worker `.claude/scratch/F-X385-R1-baseline-native1-20261128`, manifest `e5950f700dbcb3ccd3b86c7a0f656602c064b78dbe50ec3221d3cd6ab945acd8`. Independently authenticated its15 payloads, direct receipt, raw compiler error and unchanged source maps. SOURCE PRE/POST and LIB PRE/POST are byte-identical, with239 recorded guard roles. The sole started child53925 was directly waited, exiting101 between00:59:37.866732 and01:00:56.785581 UTC on2026-11-28. CAT and BODY are explicitly unvisited. The wrapper retains the compile failure rather than crediting a semantic result.

## D1, Q1194, diagnostic JSON requires unsupported Result serialization

Citation: worker `crates/rdocx/src/comparison.rs:37317`, preserved at `.claude/scratch/F-X385-R1-tests1-20261128/comparison.rs.tests-only:37317`. Actual compiler evidence is `.claude/scratch/F-X385-R1-baseline-native1-20261128/LIB.stdout:235`.

The new case event passes `guards`, a `Vec<Result<usize, String>>`, directly as JSON guard_results. This build does not implement serde Serialize for that Result. Compiler E0277 identifies this exact diagnostic expression and the resulting vector serialization requirement. The test binary therefore never qualifies, independently of any drawing, complex Field, graph or public comparison behavior.

Recommend the adopted output-only correction: format each actual guard Result into a serializable string for the diagnostic event, retaining the original typed Results for all deciding assertions. Do not add a serialization dependency, change product code, weaken any fixture or replace actual Results with presumed errors. Preserve this failed source and runtime intact, then qualify the corrected tests with a new current artifact and the intended catalogue/body.

## Reached and unvisited obligations

The source proposes12 independent inline/anchor, Run/Word/Character and unchanged/changed cases. It requires normal public image construction and reopen, actual media/relationship ownership, a physical drawing plus complex PAGE Begin shared run, real parsed Field source groups, successful first snapshots and analysis-only normalization. It then records both guard Results, public Result, edited-input custody and refusal atomicity before aggregate success assertions. These are source assertions, not runtime observations from this attempt.

No test body ran. All12 input-admission and snapshot premises, every guard and public Result, counts, graph assertions and atomicity checks remain unvisited. There is no evidence here of a product refusal, semantic mismatch, admitted fixture, repaired behavior or destination lifecycle. Earlier design evidence and proposed mandatory-read behavior receive no new execution credit. R2-R7, later downstream and installed consumers, meaningful mutants, implementation review and final gates remain pending.

Only this report was written. No source, fixture, plan, scratch, Git, target, executable, compiler or product operation was performed by the reviewer. Review END and report lease released.
