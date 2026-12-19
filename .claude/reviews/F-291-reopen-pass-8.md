# F-291, scope reopen, pass 8

**Reviewed**: Working diff on `sprint/s99` at `9df99d28bad32a6052cef9a8f68d9d15258dd579`. Six files, 85 insertions and 15 deletions. Diff SHA-256 `c580a4348025a4367eba91245a7f59fffa54d144e377d37940b560b04c6ed3c3`.

**Implementer**: Codex, sprint integration session.

**Reviewer**: Codex, independent `close_audit` session.

**Verdict**: 2 defects, 1 smell, 0 nitpicks.

## Defects

### D1, the reopen command does not establish a completed provider prefix

`scripts/sprint_workflow.py:4298`

The guard accepts any completed record with a consumed handoff and a truthy integration field. It checks neither a recorded local dependency prefix nor whether the integration commit exists and is an ancestor of the current sprint. It also allows reopen after a dependent has started from the previous provider. I invoked the actual handler with in-memory run state. It reopened a completed record with no dependency prefix and integration text `not-an-integrated-commit`. It also reopened a record with F-292 already running on the previous Base. Require an actual recorded local prefix and integrated ancestor. Refuse or explicitly reconcile started dependents before invalidating their prerequisite. Independent F-294 should remain eligible to run. The new test at `scripts/test_sprint_workflow.py:13154` admits the missing-prefix case as its only success fixture.

### D2, ordinary flag handling can reapply the worker facts that reopen clears

`scripts/sprint_workflow.py:4315`

The reopen branch archives and removes worker facts, but then applies the normal owner and worker overrides. An actual in-memory invocation with `--owner codex --head stale --handoff consumed --integration-commit stale` reported success and left all of those facts active on the resulting approved feature. Reject contradictory flags before any state change, clear active ownership as part of reopen, and test that the previous facts appear only in history.

## Smells

### S1, make linked selected resolution observable in the acceptance matrix

`.claude/plans/F-291-design.md:69`

The design requires linked selected resolution at line 23, and A291-2/C2 name the full-grid lifecycle. The matrix does not name selection by an individual affected revision or say whether selecting it resolves the entire linked structural edit or refuses without mutation. A partial publisher could pass bulk accept and reject. Add a focused selected-resolution case for each direction. State that the existing split is available at the requested boundary so a nonadjacent span cannot be mistaken for an admissible donor.

## Nitpicks

Zero findings.

## Evidence and scope

- The metadata restores F-291 as a pending capability owner at `docs/hld/02-scope-and-non-goals.md:325`, `docs/sprints/BACKLOG.md:524` and `docs/sprints/CURRENT_SPRINT.md:20`. The authoring, save and reopen, determinism, layout and render changes are accurately marked partial for the expanded capability. Existing read and remove remain covered. F-294's in-progress status is unchanged.
- The plan records Q-S99-04 and distinguishes the verified grid-preserving provider and existing Word observations from the full-grid implementation, its new local provider gate and final Word qualification at `.claude/plans/F-291-design.md:97`. The historical integration commit is an ancestor of the current canonical branch. The expanded Word gate has no completion claim in this diff.
- The existing live-owner assertion and capability matrix validation passed, along with the new reopen test for its supplied conditions. Scoped prose and diff hygiene passed. The in-memory counterexamples exercised the same handler without changing sprint state.

## Not found

No product or binding change, weakened capability ownership invariant, unrelated worker change, or premature full-grid native acceptance claim.
