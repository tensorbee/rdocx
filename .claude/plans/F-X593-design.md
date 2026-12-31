# F-X593, Scope the README CI badge to main pushes

**Status**: completed
**Sprint**: S100
**Size**: S
**Depends on**: F-X592

## Problem

The root README CI badge selects the default workflow result. On main,
manual runs can produce a different result from the main push history.

## Spec reference

- `docs/hld/14-development-backlog.md`, F-X593 main-push badge gate.
- `docs/hld/15-build-and-toolchain.md`, GitHub CI visibility and release evidence.

## Approach

Set the badge alt text to Main CI and use the existing CI workflow badge
URL with `branch=main&event=push`. Link to the same workflow's Actions
listing with `query=branch%3Amain+event%3Apush`.

## Consumer map

| Rule | Consumer | Evidence |
|------|----------|----------|
| Main push CI visibility | README badge image and linked Actions list | Exact URL regression and GitHub public run history |

## Behavior contracts and evidence

GitHub documents the branch and event selectors for workflow badges.
Main push run 52525185804 succeeded and the later main manual run
52589732600 failed. Both public badge URLs returned HTTP 200 at review.
See [GitHub's workflow status badge reference](https://docs.github.com/en/actions/how-tos/monitor-workflows/add-a-status-badge).

## Dependency readiness

F-X592 is done. The existing CI workflow and main branch are the inputs.

## Acceptance criteria

| ID | Input | Required result | Evidence |
|----|-------|-----------------|----------|
| A6 | Passing main push and newer failed manual run | Both README URLs filter main push runs and still display a failed main push when it is the selected result | `test_root_readme_ci_badge_reports_main_pushes` and public Actions observations |

## Test matrix

| Case | Input | Expected | Wrong behavior rejected |
|------|-------|----------|-------------------------|
| C6 | Main branch push and manual run with different outcomes | Both selectors on the badge and on its link | A branch-only badge that shows a manual run |

## Test plan

Run the existing README regression entry point with
`test_root_readme_ci_badge_reports_main_pushes`,
`test_root_readme_leads_with_proven_capabilities` and
`test_all_readme_local_links_resolve`. Run prose and agent-skill checks.
The full integrated verification owns the final README and repository
policy checks.

## HLD impact

- `docs/hld/15-build-and-toolchain.md`, the public CI badge selectors.

## Risk routing

README compatibility and hosted status semantics. Use the documented
GitHub selectors, the exact Markdown regression and the final README gate.

## Hash harness

Unchanged. The README badge has no product rendering inputs.

## Implementation checklist

- [x] Scope both README URLs.
- [x] Verify the exact selectors and public run evidence.

## Decisions

The maintainer approved delivering A6 in F-X593 and carrying the
remaining cancellation policy to S101 as F-X594. Required signed native
release evidence stays in force.

## Open questions

None.
