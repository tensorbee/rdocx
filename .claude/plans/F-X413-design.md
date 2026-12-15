# F-X413, Reach top rank on neurotic_docx_bench 2026-12 across conversion, hostile inputs and redlines

**Status**: completed
**Sprint**: S96.2
**Size**: M
**Depends on**: F-X413a, F-X413b, F-X413c, F-X413d, F-X413e

## Problem

Issue #456 (`arthrod`, `neurotic_docx_bench` edition 2026-12) published `rdocx-0.17.0` at `54.48` ITT (`--revision-view tracked`, `989/1000`), `48.21` ITT (default) and `74.2` on hostile inputs (`bombs_2612`), and offered optional README benchmark badges. Per the 2026-12-11 user objective to take top rank on the `neurotic_docx_bench` board, implementation is split across five children (`F-X413a` through `F-X413e`). This parent story is the completion umbrella: it owns zero independent product source edits, verifies the final integrated `convert_1000`, `bombs_2612` and `redline_1000` numbers once all five children land, removes any remaining temporary `/tmp/neurotic_docx_bench` scratch data (disk hygiene), and executes the user's decision on adopting the optional `README.md` benchmark badge (`Q-S962-10`).

## Spec reference

- `docs/hld/04-opc-and-packaging.md`, "Stored-package validation and damaged-input refusal".
- `docs/hld/08-rendering-spec.md`, "Word revision views".
- `docs/hld/12-testing-strategy.md`, "The Word render fidelity gate".

## Approach

Umbrella rollup story with no standalone Rust product source edits:
1. Wait for all five children (`F-X413a`, `F-X413b`, `F-X413c`, `F-X413d`, `F-X413e`) to complete and integrate on `sprint/s96.2`.
2. Run one final integrated qualification check across `convert_1000`, `bombs_2612` (convert + redline) and `redline_1000` against the unified `sprint/s96.2` `rdocx-cli` binary ahead of `F-X321` (`0.18.0`), recording exact integrated numbers in `docs/hld/12-testing-strategy.md`.
3. Apply `Q-S962-10` on whether to add the optional `neurotic_docx_bench` badge to `README.md` (if adopted, verify `prose_check.py` and `readme_doctests.py`).
4. Remove `/tmp/neurotic_docx_bench` and all temporary benchmark artifacts to leave host disk clean.

## Consumer map

| Rule | Entry points and outputs | Shared provider and caller policy | Lifecycle stages compared |
|---|---|---|---|
| Integrated `neurotic_docx_bench` acceptance and optional README badge | `rdocx-cli` (`convert`, `compare`, `accept`, `reject`), `README.md`, `docs/hld/12-testing-strategy.md` | Children `F-X413a` to `F-X413e` own all code changes. `F-X413` owns final integrated rollup and `README.md` badge | Final integrated qualification ahead of `F-X321` |

## Behavior contracts and evidence

| Surface or placement | Exact behavior and boundary examples | Primary source identity and location | Local discriminator or pending evidence |
|---|---|---|---|
| Final integrated `neurotic_docx_bench` scorecard | `convert_1000` `1000/1000` (target ITT `> 80.0`), `bombs_2612` convert and redline `>= 98.9` (target `100.0`), `redline_1000` top-tier semantic/visual parity, plus explicit `README.md` badge disposition | Issue #456 (`arthrod`, `2026-12-07`) and `neurotic_docx_bench` edition `2026-12` pinned SHA-256 fixtures | Final integrated benchmark evidence table recorded in `docs/hld/12-testing-strategy.md` |

## Dependency readiness

- `Depends on`: `F-X413a` (approved), `F-X413b` (approved), `F-X413c` (approved), `F-X413d` (approved), `F-X413e` (approved).
- Parent closes only after all five children complete per `.claude/WORKFLOW.md`, "Sub-IDs when a story splits". Approved after all five child plans and `Q-S962-10`.

## Acceptance criteria

| ID | Input or setup | Expected observation or refusal | Consumers | Local test | Final gate or pending evidence |
|---|---|---|---|---|---|
| A1 | All five children `F-X413a` through `F-X413e` integrated on `sprint/s96.2` | Final integrated `convert_1000`, `bombs_2612` and `redline_1000` scores meet target thresholds with zero regressions across tracks | `rdocx-cli`, `docs/hld/12-testing-strategy.md` | All child regressions green | Final integrated benchmark run recorded in HLD12 |
| A2 | Optional `README.md` benchmark badge from Issue #456 | Applied or explicitly declined per `Q-S962-10`. `prose_check.py` and `readme_doctests.py` pass | `README.md` | `prose_check.py` + `readme_doctests.py` | Included in `/verify --full` |
| A3 | Host disk cleanup | `/tmp/neurotic_docx_bench` and all temporary benchmark PDFs/PNGs/JSONs removed before sprint verification | Host disk | `/microscope` `hygiene` check clean | Verified at final `/sprint-review S96.2` |

## Test matrix

| Case | Modes or state combined | Expected difference or agreement | Wrong implementation rejected |
|---|---|---|---|
| C1 | Integrated `rdocx-cli` running `convert_1000` + `bombs_2612` + `redline_1000` together | `F-X413b` admission bounds do not regress `F-X413a`/`c`/`d` `1000/1000` conversions, and `F-X413c`/`d` layout changes do not regress `bombs_2612` | Individually passing child branches that conflict when integrated (e.g. a layout fix slowing `B9` or `S4`/`S5`) |

## Rejected alternatives

- **Closing `F-X413` after triage alone without closing the leaderboard gaps**: rejected per the user's 2026-12-11 objective to come at the top of the `neurotic_docx_bench` board.

## Test plan

**Test gate**: `regression` (from `docs/hld/14-development-backlog.md`).

| Timing | Category | Test | Asserts |
|---|---|---|---|
| local scoped | policy | `python3 scripts/prose_check.py` and `python3 scripts/readme_doctests.py` | Clean README / HLD12 updates |
| final sprint | oracle | Final integrated `convert_1000`, `bombs_2612` and `redline_1000` rollup | All targets verified on integrated tree and `/tmp` scratch removed |

## HLD impact

- `docs/hld/12-testing-strategy.md` (final integrated `neurotic_docx_bench` 2026-12 scorecard rollup)

## Risk routing

- **An external oracle comparison** (`.claude/skills/differential-testing.md`): pin `neurotic_docx_bench` edition `2026-12` (`bench_version=1.2.0`).
- **Contributed PR or new issue acceptance** (`.claude/commands/design.md`): closes every item from Issue #456 (`arthrod`), including the optional badge decision.

## Hash harness

Expected to be unchanged by the umbrella itself (any deliberate Word layout deltas are declared by `F-X413c` and `F-X413d`).

## Implementation checklist

- [ ] Confirm `F-X413a` through `F-X413e` are completed and integrated on `sprint/s96.2`.
- [ ] Run final integrated `convert_1000`, `bombs_2612` and `redline_1000` verification and record exact numbers in `docs/hld/12-testing-strategy.md`.
- [ ] Apply `Q-S962-10` on `README.md` benchmark badge.
- [ ] Delete `/tmp/neurotic_docx_bench` and verify zero leftover ad hoc files on disk.
- [ ] Run `/microscope F-X413 --working` (including `hygiene`) and `/verify --scoped F-X413`.

## Open questions

| ID | Affected F-IDs and A-IDs | Decision and recommendation | Status and answer/source |
|---|---|---|---|
| Q-S962-10 | `F-X413` A2 | Wait to add the `neurotic_docx_bench` badge to `README.md` until after `0.18.0` is re-measured and published on the updated `neurotic_docx_bench` leaderboard (Recommended so the badge reflects the new #1 ranking rather than the 2-star `0.17.0` row) vs adding the current 2-star `edition-2026-12` badge to `README.md` now vs declining the badge. | Answered 2026-12-11 by user: Recommended (wait until `0.18.0` is re-measured and published on the updated leaderboard before adding the badge). |
