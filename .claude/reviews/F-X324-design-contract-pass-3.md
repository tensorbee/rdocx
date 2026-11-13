# F-X324, design contract, pass 3

**Reviewed**: `F-X324-design.md` draft revision 3 (sha256 6c28c64557c314ff52c2bdebef38924de7f060d3e472f74da9899f0ae50c059d, 219 lines). I diffed it line by line against revision 2 (`r2/F-X324-design.rev2.md`, sha256 1bd6f7cc, equal to the pass 2 subject). Revision 3 changes plan text only, so no product evidence was rerun. Source was read at canonical `sprint/s96.1` d4bf89dd.
**Reviewer**: independent design contract reviewer, not the drafter
**Verdict**: 0 defects, 0 smells, 1 nitpick

## Pin check

Revision 3 pins 5966c8a2. `git diff --stat 5966c8a2 d4bf89dd` touches the F-X326 and F-X327 plans and reviews and the tracker and backlog lines for their approval and claims. It touches no crate, `Cargo.*` or script file, and no line of the F-X324 or F-X330 backlog entries, so every source citation still holds. At d4bf89dd the F-X324 to F-X327 intake is at `docs/sprints/CURRENT_SPRINT.md:355-357`. The plan pins 5966c8a2 explicitly, so that move is no finding.

## Pass 2 findings

| Pass 2 finding | Status | Evidence |
|---|---|---|
| S1, Q-F324-3 still pending although F-X330 was registered | Closed | Q-F324-3 is answered as F-X330 under Q-S961-INT-40, with date and dependency (`F-X324-design.md:219`). Findings outside scope opens "answered by F-X330" and names the registration (`:205`, `:211`). Dependency readiness names F-X330 as the one named dependent and cites `docs/hld/14-development-backlog.md:9550-9557` and the intake at `docs/sprints/CURRENT_SPRINT.md:343-345` (`:108`). Both cites are correct at 5966c8a2. Semver and Contract closure refer to F-X330 (`:86`, `:201`). The header is re-pinned to 5966c8a2 and states that only tracker text changed from 8af7366b (`:9`) |
| Nitpick, the custody test text has 8 lines | Closed | `F-X324-design.md:124` and checklist `:191` require extending it to the 15 lines of A1 and running rustfmt |

## Defects

None.

## Smells

None.

## Nitpicks

- `F-X324-design.md:108`, Dependency readiness still cites the intake section as `CURRENT_SPRINT.md:348`, which was its line at 8af7366b. At the 5966c8a2 pin it is `:351-353`, as the header (`:9`) already says. Correct it at the next edit or at claim.

## New findings introduced by revision 3

None. Every changed line is a disposition, citation or wording change for the pass 2 findings. The approach, signatures, consumer map, acceptance criteria, test plan, HLD impact, risk routing and hash harness statement are unchanged from revision 2, which pass 2 found clean apart from S1. The wording that F-X330 moves no F-X324 expectation still holds, because none of the fifteen A1 lines starts with `|` or `:`, carries `\r`, or is a delimiter-shaped line under F-X330's proposed rule. prose_check reports 0 violations on revision 3.

## Not found

correctness, contract, panics, tests, structure and hash harness: unchanged from pass 1 and pass 2.

Verdict: approve
