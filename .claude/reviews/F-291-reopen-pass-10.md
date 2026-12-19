# F-291, scope reopen, pass 10

**Reviewed**: Working diff on `sprint/s99` at `9df99d28bad32a6052cef9a8f68d9d15258dd579`. Six tracked changes, 190 insertions and 20 deletions. Diff SHA-256 `d6102182229d6767415fa80e474ef16ab338e51084b3df555e3594480af56e95`.

**Implementer**: Codex, sprint integration session.

**Reviewer**: Codex, independent catalogue session.

**Verdict**: 1 defect, 0 smells, 0 nitpicks.

## Defects

### D1, the reopen guard confuses reviewed worker identity with other facts in the same review

`scripts/sprint_workflow.py:4345` and `scripts/sprint_workflow.py:4359`

The genuine prefix opens with its actual checkpoint and worker source. The new proof uses an unscoped fixed-string grep for the recorded worker Head anywhere in a metadata review. The historical review records both the integration commit in its Reviewed header and the worker source in its evidence. I replaced only the recorded worker Head `a5871b25ac25fd13255aa4caa24e1603021ba283` with the different integration SHA `0ff07dc8ed0161f58c6477ce3db4e63a8568e908`, then used the real checkpoint `c4cc3cb68120f94d1fbf3f31418606067549fa80`. The actual Git subprocesses and handler accepted the mismatch and archived the integration SHA as the worker Head.

The checkpoint SHA is also treated as any snapshot carrying the three historical files and a review match. Supplying reviewed canonical HEAD `9df99d28b`, a later comment-policy commit, succeeded and replaced the exact checkpoint SHA in the archived provenance. Bind the worker identity to the specific worker-source evidence and tie the checkpoint argument to the actual provider completion event, retaining the distinct source, integration and checkpoint identities. Add a mismatched worker-SHA case and a descendant carrying unchanged evidence. The existing mock returns success for the review lookup irrespective of the content at `scripts/test_sprint_workflow.py:13229`.

## Smells

Zero findings.

## Nitpicks

Zero findings.

## Resolved findings and controls

- D3 is resolved. The dependent guard checks every recorded worker fact other than wave planning at `scripts/sprint_workflow.py:4324`. A blocked consumer carrying branch, worktree, Head and handoff was refused. The genuine checkpoint preserved the independent running F-294 session.
- Prior D2 remains resolved. Caller worker overrides are rejected before archival at `scripts/sprint_workflow.py:4322`. Ordinary transitions out of completed remain terminal. A prior full verification, a sprint review, and an unrelated integration SHA were each refused in separate actual-handler checks.
- S2 is resolved. The behavior table distinguishes the preserving path and linked full-grid group at `.claude/plans/F-291-design.md:55`. The scoped regression requires both whole-document and selected resolution, exact original and accepted geometries and unrelated revision preservation at `.claude/plans/F-291-design.md:89`. The checklist at line 119 distinguishes completed historical scope from pending full-grid implementation and review. Q-S99-04 remains recorded.
- Three targeted Python tests passed for the reopen guard, live capability owners and capability matrix. Scoped prose and diff checks passed. The actual-Git checks intercepted only the loaded state and its write. The sprint run state was untouched.

## Not found

No product edits, premature native full-grid qualification, weakened capability ownership assertion or unrelated worker change.
