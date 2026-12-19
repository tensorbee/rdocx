# F-291, scope reopen, pass 9

**Reviewed**: Working diff on `sprint/s99` at `9df99d28bad32a6052cef9a8f68d9d15258dd579`. Six tracked changes, 137 insertions and 15 deletions. Diff SHA-256 `a4ccf1e139db836fb73f1ba02af95599b33b4910dbabdeefc3aca7a505005ec8`.

**Implementer**: Codex, sprint integration session.

**Reviewer**: Codex, independent catalogue session.

**Verdict**: 2 defects, 1 smell, 0 nitpicks.

## Defects

### D1, the reopen guard still admits an unbound or finally accepted provider record

`scripts/sprint_workflow.py:4298` and `scripts/sprint_workflow.py:4328`

The wave plan supplies recorded consumers, but `prefix_for` expresses what the orchestrator plans to checkpoint. It does not record that the scoped provider approval actually occurred at the supplied integration commit. The ancestry subprocess does run, but it will accept any existing ancestor. I invoked the handler with a copy of the actual S99 state and actual Git ancestry, replacing only F-291's integration commit with the unrelated canonical HEAD `9df99d28b`. It reopened and archived that value as the previous provider. The same handler also accepted a supplied already-passing full verification and clean sprint review record, with the approved design and implementation phase in place. A revised plan can restore approved status, so the current plan text alone cannot distinguish prior final completion from an earlier local prefix after re-entry into implementation. Bind the reopening decision to affirmative local checkpoint evidence for this feature and its exact recorded source and integration identities. A planned edge and an ancestor are necessary checks but leave that binding unproved.

### D3, stale dependent worker facts can survive and authorize reopen

`scripts/sprint_workflow.py:4318` and `scripts/sprint_workflow.py:4347`

The guard blocks a running, reviewed or completed consumer and some worker facts. It overlooks `branch`, `worktree`, `head` and `handoff`, which ordinary `mark-feature` can write independently. With real Git ancestry and captured state writes, F-291 reopened when its F-292 consumer was blocked and retained a worker branch, worktree, head and pending handoff without a Base or owner. It also reopened when F-292 was approved and retained only its worker branch. Such a record is stale or incomplete worker custody and cannot establish an unstarted dependent. Reject any active worker fact other than wave planning on each recorded dependent, or reconcile it explicitly before reopening. The existing refusal for independent F-294 should remain unaffected, since F-294 is outside the F-291 prefix consumers.

## Smells

### S2, reconcile the new full-grid contract with the existing behavior and local-gate rows

`.claude/plans/F-291-design.md:55`, `.claude/plans/F-291-design.md:89` and `.claude/plans/F-291-design.md:119`

A291-2 and C2 now expressly require selected resolution by a constituent ID, in each direction, and line 21 limits the existing split route to the requested boundary. This resolves pass 8 S1. The behavior row still directs the implementer to preserve existing grid widths for every structural edit and describes selected resolution as a cell or marker operation only. The named local test row still asserts the old grid-preserving lifecycle, and the implementation checklist marks the named scoped tests and microscope complete even though the reopened full-grid case requires both. Label the existing observations as the completed grid-preserving prefix. Give the added full-grid case its own pending checks, including exact accepted and original geometry, group-wide selected resolution in both directions, and preservation of unrelated revisions.

## Nitpicks

Zero findings.

## Evidence and scope

- Pass 8 D2 is resolved. The explicit branch refuses caller owner and worker fact overrides before altering state at `scripts/sprint_workflow.py:4316`. Successful archive placement preserves the existing Base, Head, consumed handoff marker and integration commit separately, removes those active worker fields and clears active owner at `scripts/sprint_workflow.py:4334`. The ordinary completed state has no forward transitions.
- The actual historical integration `0ff07dc8ed0161f58c6477ce3db4e63a8568e908` exists and is an ancestor of the reviewed branch. Q-S99-04 and the historical grid-preserving evidence remain explicit at `.claude/plans/F-291-design.md:97` and `.claude/plans/F-291-design.md:129`. These establish actual current F-291 history independently of the generic reopen command's weaker guard.
- DOCX-058 returns to partial with F-291 as its live owner at `docs/hld/02-scope-and-non-goals.md:325`. BACKLOG and CURRENT_SPRINT restore F-291 to pending at `docs/sprints/BACKLOG.md:524` and `docs/sprints/CURRENT_SPRINT.md:20`. The displayed backlog summary agrees, and the unrelated in-progress F-294 row remains unchanged.
- The targeted reopen, live-owner and matrix classification tests passed. Scoped prose and diff checks passed. The four counterexamples used the actual handler with copies of current state, real Git ancestry and a captured write. The sprint state was untouched.

## Not found

No product or binding edits, premature Word full-grid acceptance claim, weakened live-owner assertion, or unrelated worker edits.
