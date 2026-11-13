# F-X324, design contract, pass 2

**Reviewed**: `F-X324-design.md` draft revision 2 (sha256 1bd6f7cc7352dc94286b8645b70f8098e2cbb5d9944aba24558a6ff6aa0fdcdd, 211 lines), diffed line by line against revision 1 (`r2/F-X324-design.rev1.md`, sha256 fdba60f5, equal to the pass 1 subject). Revision 2 changes plan text only, and its expected values were checked against `probe-out/proto-stories.md` and `logs/f324-proto-probe.log`. Source read at canonical `sprint/s96.1` 5966c8a2.
**Reviewer**: independent design contract reviewer, not the drafter
**Verdict**: 0 defects, 1 smell, 1 nitpick

## Pin check

Revision 2 pins 8af7366b. `git diff --stat 8af7366b 5966c8a2` touches only `docs/hld/14-development-backlog.md`, `docs/sprints/BACKLOG.md`, `docs/sprints/CURRENT_SPRINT.md` and `docs/sprints/SPRINT_PLAN.md`, all for the F-X330 registration. Every cited source line is therefore unchanged. The F-X324 to F-X327 intake moved again, to `docs/sprints/CURRENT_SPRINT.md:351-353`. The plan states its pin explicitly, so that move is no finding.

## Pass 1 findings

| Pass 1 finding | Status | Evidence |
|---|---|---|
| S1, the table and block finding had no Q-ID or disposition and missed two variants | Partly closed, see S1 below | `F-X324-design.md:197-204` records all three variants with their evidence and the shared-writer ruling. `:211` adds Q-F324-3. The disposition is stale against 5966c8a2 |
| Nitpick 1, A1 used 8 of 15 lines | Closed | `F-X324-design.md:105`, `:109`. The fifteen expected values equal the prototype's observed body and story blocks line for line (`probe-out/proto-stories.md`, `logs/f324-proto-probe.log:112-113`, `equal true` for header and footer). `\===` and `back\\slash` follow from `markdown.rs:464` and `:687` |
| Nitpick 2, no double-escape mutant | Closed | `F-X324-design.md:127`, `:154`, `:185`. N6 is named, with A1's exact equality as its discriminator, and is first run at implementation, as stated |
| Nitpick 3, two rejected alternatives missing | Closed | `F-X324-design.md:143-144` |
| Nitpick 4, intake citation | Closed | `F-X324-design.md:9`, `:101`, pinned to 8af7366b |
| Q-F324-1, Q-F324-2 | Answered | `F-X324-design.md:209-210`, with provenance |

## Defects

None.

## Smells

### S1, Q-F324-3 is still pending although the user has registered F-X330
`F-X324-design.md:197`, `F-X324-design.md:203`, `F-X324-design.md:211`, `F-X324-design.md:101`, `docs/hld/14-development-backlog.md:9550-9557`

At 5966c8a2 the user has answered the question Q-F324-3 asks. F-X330, "Escape carriage returns and table delimiter rows in Markdown conversion", is registered in S96.1 under Q-S961-INT-40. It depends on F-X324 and covers all three variants through the F-X324 helper (`docs/hld/14-development-backlog.md:9550-9557`, `docs/sprints/CURRENT_SPRINT.md:343-345`). Revision 2 still says "The INT is asking the user whether to register a separate S96.1 F-ID" (`:203`), the section opens "Referenced finding, Q-F324-3, pending" (`:197`), and the Q-F324-3 status reads "Pending, the INT is asking the user" (`:211`). Dependency readiness speaks of "a follow-up for Q-F324-3" (`:101`). `/design` requires answered decisions to be preserved with their answer and provenance. An open row would also go back into the consolidated question round. F-X330 is also F-X324's one named dependent, since it reaches stories through `escape_markdown_text`, so the plan should name it.

Repair, text only:
- Set the Q-F324-3 status to "Answered: registered as F-X330 by the user under Q-S961-INT-40 on 2026-11-13, depending on F-X324".
- In Findings outside scope and Dependency readiness, replace the pending wording and "a follow-up for Q-F324-3" with F-X330.
- Re-pin the header to 5966c8a2, or state that 8af7366b to 5966c8a2 changed tracker text only.

No evidence needs rerunning.

## Nitpicks

- `F-X324-design.md:117`, the rustfmt-clean test text in `proto/f324-test.fmt.diff` still carries eight lines, and the plan asks the implementer to extend it to fifteen. That is acceptable, because the fifteen expected strings are written out in A1. The implementer must still rustfmt the extended text, and the checklist could say so.

## New findings introduced by revision 2

None, apart from S1's stale status. The revision touches no contract outside the pass 1 findings. Semver, the consumer map, the Behavior contracts row, the test plan commands, the HLD impact and the hash harness statement are unchanged from revision 1. Revision 1 stood clean on all of them in pass 1. The added wording that F-X330's fix moves no F-X324 expectation is correct, because none of the fifteen A1 lines starts with `|` or `:` or carries `\r`. prose_check reports 0 violations on revision 2.

## Not found

correctness, contract, panics, tests, structure and hash harness: as pass 1, unchanged by revision 2.

Verdict: revise
