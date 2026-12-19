# F-X426, Verify comparison on the original reported document pair

**Status**: approved
**Sprint**: S113
**Size**: S
**Depends on**: F-X421

## Problem

The six public synthetic pairs now compare and resolve. Issue #453 says the original documents are private. `comparison.rs` and `regression_test.rs` cover the reduced mechanisms. The unreduced trigger and Word open remain pending.

## Spec reference

HLD03, Comparison source and analysis ownership. HLD12, native qualification. F-X421 and Issue #453 body SHA-256 `59463b80115a4ceb69eb16cf8fdf81a6f9347b6accf8d3daf4f3443d0f42c538`, comment `7754224210`.

## Approach

Accept a privately supplied original pair, sanitized equivalent retaining the same trigger, or equivalent reporter-run evidence. Pin build and exact comparison options `granularity='word', ignore_fields=True, ignore_formatting=True`. Use strict compare without pre-stripping bookmarks. Save/reopen pending output in Word and resolve both branches. Compare applicable stories keyed by story kind, part and owner. Honor documented original-side cached field results in ignored-fields mode. Record private evidence through authorized storage and hashes without checking files in. If a distinct remaining failure reproduces, re-estimate and revise design before remediation.

## Consumer map

| Rule | Entry points and outputs | Shared policy | Lifecycle |
|---|---|---|---|
| Strict redline | Native `Document::compare`, installed Python `compare`, CLI compare | Same word granularity and ignore switches | Original, edited, pending and reopened |
| Resolved stories | `accept_all`, `reject_all`, CLI `accept` and `reject`, `story_items` | Compare by story identity and agreed ignore settings | Both saved branches and Word reopen |

## Behavior contracts and evidence

| Surface | Expected behavior | Reference | Evidence |
|---|---|---|---|
| Public controls | Cell merge/split, final hyperlink cell/body changes, bookmarked heading adjacent to hyperlink, generated bookmark renumbering preserve correct resolutions | Full reporter snippets, Issue #453 exact source pin | A426-1 |
| Original trigger | Same qualifying effect, identity and artifact provenance through Word, with full expected story checks except documented ignored cache | Issue #453 and F-X421 | A426-2 and A426-3 |

## Dependency readiness

F-X421 done. The historical run of the six public controls is retained at `/tmp/rdocx-s962-public-repros.VOGRjM/issue-453-stable-memory.log`. The private pair or equivalent remains unavailable locally. The reporter says the originals are not shareable. Request sanitized equivalent or versioned checks only with authorization to contact.

## Acceptance criteria

| ID | Input | Expected | Consumers | Local evidence | Final evidence |
|---|---|---|---|---|---|
| A426-1 | All six public reduced pairs | Native strict compare, save/reopen, exact accepted/rejected supported story equality | Native, Python and CLI | Replay Issue #453 helper under a temporary directory plus `fx421_compare_handles_renumbered_toc_bookmarks` | Public controls on integrated source |
| A426-2 | Authentic private/sanitized pair or equivalent reporter run | Current strict comparison saves, Word opens without repair and pending state is inspectable | Word, Native, Python and CLI | A426-1 only covers reduced cases | Actual private/reporter evidence, pending |
| A426-3 | Two independently resolved copies of A426-2 | Accept gives edited stories, reject gives original stories after save and reopen | Native and Word | A426-1 reduced counterparts | Original/equivalent versioned evidence |

## Test matrix

| Case | Modes | Expected | Discriminates against |
|---|---|---|---|
| C1 | Final versus middle paragraph and bookmark renumbering with live links | Both branches fully restore story structure | Tests only compare success or visible redline |
| C2 | Unreduced original and its explicitly equivalent trigger | Preserve actual option path and both resolutions | Passing synthetic controls claimed as original proof |

## Rejected alternatives

Treating a dropped/recreated bookmark or a public synthetic fixture as the private trigger silently changes the issue contract.

## Test plan

| Timing | Category | Test | Assertions |
|---|---|---|---|
| Scoped | regression | Existing F-X421 bookmark regression and all six pinned reporter inputs via installed public Python | Scope reduction is explicit |
| Final | round-trip | Exact authentic input and app build, strict compare, Word open/save/reopen, independently save both resolution branches and compare story map | Pending until equivalent reporter evidence exists |

**Test gate**: round-trip.

## HLD impact

- `docs/hld/12-testing-strategy.md`

## Risk routing

External oracle, compatibility and issue acceptance. Pin reporter and Word versions, typed option route, strict behavior and final hash, and record private evidence without committing binaries.

## Hash harness

Ordinary deterministic outputs are expected to stay byte-identical on this draft route. Any identified behavior repair requiring a baseline delta must be explicitly declared and reviewed before updating the baseline.

## Implementation checklist

- [ ] Run the six public controls. Obtain authorized private or sanitized evidence, or equivalent reporter execution. Re-estimate and amend only if a real residual fails.

The contract covers the named operations, imported states and public routes above. Pending tools and evidence remain due at the stated gate. A source diagnosis outside this contract requires a design revision before repair.

## Open questions

On 2026-12-18 the six public cases and a new synthetic case combining the reported edit classes passed exact supported story checks after accept/reject and save/reopen on the pinned 0.18.0 binding. Word 16.115.3 build 26112915 opened, saved to separate files and ordinarily reopened the synthetic pending and resolved outputs without repair. The Word-saved pending file retained 15 revisions. The two Word-saved resolution branches matched their intended stories exactly. The F-X426 section of `.claude/scratch/S98-generated-native-evidence.zip` retains the fixtures and results. A426-2 and A426-3 still need proof that the original trigger is equivalent.

| ID | Affected F-IDs and A-IDs | Decision and recommendation | Status and answer |
|---|---|---|---|
| Q-S97-01 | All seven stories, all A-IDs | Keep all seven stories in S97 and allow extra time for native and reporter qualification. | Answered by the user on 2026-12-16, option A. Superseded for sprint placement on 2026-12-18 by the [S97 carry decision](../../docs/sprints/SPRINT_PLAN.md#sprint-s97-fillable-pdf-forms-and-word-issue-follow-ups). |
