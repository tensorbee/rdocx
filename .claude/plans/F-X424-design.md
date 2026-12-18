# F-X424, Qualify shared footnote references across a Word save

**Status**: approved
**Sprint**: S97
**Size**: M
**Depends on**: F-X272a, F-X287, F-X421

## Problem

The one-release Q-A430-28 exception recorded an unobserved native positive. `crates/rdocx/src/comparison.rs` and normal-note ownership regressions cover the library state. A Word cross-reference displaying the same note number need not be a physical reference.

## Spec reference

HLD03, Comparison source and analysis ownership and note custody. HLD12, native note acceptance. F-X272a design Q-A430-28, F-X287 note-plus-body/mixed-author contract and F-X421 shifted IDs. Issue #430 body SHA-256 `ff8ca2ab095034a393439958727c4442de821bf361bb398518e38d91f4fa2152`, comment `7754211144`.

## Approach

Recover historical rejected admission receipts and seek actual Word-admitted inputs from authorized channels. Inspect `word/document.xml` and related story parts with expanded names, relationship target and normal definition identity before and after native save. Require two reference elements targeting one normal definition. Use strict compare, pending and selective resolution, then accept/reject. No API change. If the positive exposes a product defect, revise for that invariant and concrete named regressions before implementation.

## Consumer map

| Rule | Entry points and outputs | Shared policy | Lifecycle |
|---|---|---|---|
| Physical owner | Strict `Document::compare`, installed Python `Document.compare`, `rdocx compare` and resolution surfaces | Existing supported reference/definition ownership, selectors and immediate-input atomicity | Original, pending, selected, all, saved Word reopen |

## Behavior contracts and evidence

| Surface | Expected behavior | Reference | Evidence |
|---|---|---|---|
| Admission | Two physical `w:footnoteReference` elements target one existing normal definition in Word-saved bytes. A `NOTEREF` field or renumbered note is a negative. | F-X272a Q-A430-28, ECMA-376 WordprocessingML footnote reference model | A424-1 |
| Custody | Remaining reference preserves the definition. Retire a comparison-owned definition only when its last owning reference is removed. Preserve original unused definitions and unrelated pending units. | F-X272a A430-6/A430-7/A430-37 and F-X287 | A424-2 and A424-3 |

## Dependency readiness

All three providers done. Qualifying native shared-owner fixture is pending. Published issue follow-up confirms the exact evidence is still open.

## Acceptance criteria

| ID | Input | Expected | Consumers | Local evidence | Final evidence |
|---|---|---|---|---|---|
| A424-1 | Two-reference candidate and a cross-reference control | Native save retains two real references to one normal owner, or admission explicitly fails | Word and graph inspection | Physical reference inventory | Pinned Word build and stored byte hashes |
| A424-2 | Actual Word-admitted originals and edited versions | Pending comparison opens without repair. Selected resolution retains still-referenced owner and unrelated pending unit | Native, Python, CLI, Word | `fx421_compare_handles_shifted_footnote_ids` plus F-X272a custody controls | Word save/reopen and SDK Office2019/2021 |
| A424-3 | Complete and last-reference removal branches | Correct cleanup, unchanged unrelated unused definitions, exact accepted and rejected story ownership | Native, Python, CLI, Word | F-X287 custody controls | SDK and native resolved bytes |

## Test matrix

| Case | Modes | Expected | Discriminates against |
|---|---|---|---|
| C1 | True shared reference and a native NOTEREF display | Only real reference graph satisfies fixture | Counting printed numbers |
| C2 | One survivor, none, independent unrelated definition | Retirement depends on actual resolved reference graph | Global deletion or orphan definition tests only |

## Rejected alternatives

A hand-authored package that opens and then loses a reference after Word save fails admission. Earlier one-release relief cannot serve as a current positive result.

## Test plan

| Timing | Category | Test | Assertions |
|---|---|---|---|
| Scoped | regression | `cargo test -p rdocx --test regression_test -- fx421_compare_handles_shifted_footnote_ids --exact` with repository stack settings | Existing shifted ID control, not shared native proof |
| Final | differential | Word open/save/reopen of sources and pending/selected/resolved outputs plus Open XML SDK 3.0.1 Office2019/2021 `MaxErrors=0` on those bytes | Positive qualification or explicitly unavailable fixture. The pinned SDK producer is staged under `/private/tmp/s962-oracles/openxml`. |

**Test gate**: differential.

## HLD impact

- `docs/hld/12-testing-strategy.md`

## Risk routing

External oracle, physical ownership and shared consumers. Pin Word build and SDK, same-byte graph joins and tracked resolution cases. Full deterministic hash and current policy checks.

## Hash harness

Ordinary deterministic outputs are expected to stay byte-identical on this draft route. Any identified behavior repair requiring a baseline delta must be explicitly declared and reviewed before updating the baseline.

## Implementation checklist

- [ ] Recover exact rejected admission receipts. Obtain and qualify an authentic positive. Keep missing evidence pending, with the issue open.

The contract covers the named operations, imported states and public routes above. Pending tools and evidence remain due at the stated gate. A source diagnosis outside this contract requires a design revision before repair.

## Open questions

| ID | Affected F-IDs and A-IDs | Decision and recommendation | Status and answer |
|---|---|---|---|
| Q-S97-01 | All seven stories, all A-IDs | Keep all seven stories in S97 and allow extra time for native and reporter qualification. | Answered by the user on 2026-12-16, option A. Superseded for sprint placement on 2026-12-18 by the [S97 carry decision](../../docs/sprints/SPRINT_PLAN.md#sprint-s97-fillable-pdf-forms-and-word-issue-follow-ups). |
