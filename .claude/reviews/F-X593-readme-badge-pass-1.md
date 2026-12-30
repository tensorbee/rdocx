# F-X593, README badge, pass 1

**Reviewed**: working diff on `838f243c7`, A6 only, 2 files, 10 additions and 1 deletion
**Verdict**: 0 defects, 0 smells, 0 nitpicks within the reviewed scope

## Acceptance

`README.md:7` sets both selectors in the badge URL and applies the same
branch and event to its Actions link. GitHub documents the badge parameters in
[Adding a workflow status badge](https://docs.github.com/en/actions/how-tos/monitor-workflows/add-a-status-badge).
Both public badge endpoints returned HTTP 200. The
[main push run 52525185804](https://github.com/tensorbee/rdocx/actions/runs/52525185804)
succeeded and the later
[main manual run 52589732600](https://github.com/tensorbee/rdocx/actions/runs/52589732600)
failed. This separates a real failing run from the event selected by the badge.

`scripts/test_sprint_workflow.py:7716` checks the full Markdown contract.
The worker observed RED against the old badge and GREEN against the
working diff. An independent rerun of the three focused README tests
passed. The adjacent narrative and link tests exercised their expected
negative controls.

## Not found

No README correctness, test discrimination, structure or hygiene findings
within the badge diff. No source implements A1 through A5. This pass does
not certify the SemVer cancellation or publication policy or complete
F-X593.
