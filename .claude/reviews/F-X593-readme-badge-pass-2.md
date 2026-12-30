# F-X593, README badge, pass 2

**Reviewed**: working diff on `838f243c7`, 4 files, 60 additions and 121 deletions
**Contract**: badge-only design approved at `b84909389008ab6ce6c6c9e7c7b0f6ee18f082a9`
**Verdict**: 0 defects, 0 smells, 0 nitpicks

## Acceptance

A6 continues to pass the exact README contract test in
`scripts/test_sprint_workflow.py:7716`. The README image and Actions link
at `README.md:7` both select main push runs. The HLD sentence at
`docs/hld/15-build-and-toolchain.md:962` matches those two URLs.

Pass 1 recorded the actual passing main push and later failed manual run.
The README and its regression are byte-for-byte unchanged from that
pass. The new diff reconciles the approved plan and documents current
badge behavior. Compared with the canonical approved plan, the worker
plan only checks off its two local steps. F-X594 is a separate approved
carry recorded in the sprint plan.

## Not found

No correctness, design, test, documentation or hygiene findings. Final
integrated README and policy verification remains due.
