# F-X434, Improve tracked PDF markup fidelity

**Status**: approved
**Sprint**: S99.2
**Size**: L
**Depends on**: F-X432

## Carry from S99.1

The user approved closing S99.1 on the verified work. F-X434 moves to
S99.2 with its existing Mac criteria. Preserve the benchmark pins and
scoped observations. Pending implementation and qualification remain due.

## Problem

The tracked-only cohort scores 60.22 Mac and 58.88 Windows even with the 0.18.0 markup mode. A comment margin change can alter text wrapping without repairing revision display.

## Spec reference

`docs/hld/08-rendering-spec.md`, Word revision views and Word layout compatibility rules. `docs/hld/14-development-backlog.md`, F-X434.

## Scope amendment

The user deferred native Windows qualification and Windows-specific fixes to
S114 (F-X440). S99.1 acceptance for this story is the Mac lane. Published
Windows measurements remain historical baseline evidence.

## Approach

Measure separately the first visual mismatch in revision rendering, available line width, comment balloon placement and pagination. Inspect existing RevisionView, CLI convert and layout engine apply_word_comment_margin_and_balloons. Repair only the largest independently measured causes. Keep accepted and original projections and serialized revisions stable. No public signature or default change.

The CLI PDF flag exposes `accepted` and `tracked`. Observe the original
projection through the model or render the generated result of
`rdocx revision reject INPUT --output ORIGINAL` in accepted view.

## Consumer map

| Rule | Entry points and outputs | Shared provider and caller policy | Lifecycle stages compared |
|---|---|---|---|
| Markup | CLI convert --revision-view tracked, Word layout and PDF paint | Layout Engine and PDF revision/balloon renderer | Position, line count, visible markup, page geometry |
| Projections | Accepted and original Word layouts and PDF exports | Existing revision projection before layout | Logical text and unaffected deterministic outputs |

## Behavior contracts and evidence

| Surface | Exact behavior | Primary source | Discriminating evidence |
|---|---|---|---|
| Markup and comments | Revisions-only, comments plus revisions, comments-only and accepted controls establish reserve and paint effects independently. Numerics for a changed layout rule require measured Word matched fixtures and explicit plan amendment before code. | HLD 08 Word revision views, installed Word PDF comparisons | Boundary pair with and without the affected condition |

## Dependency readiness

F-X432 is pending. Use the completed font checkpoint and common baseline before measuring revision-only or balloon effects.

## Acceptance criteria

| ID | Input or setup | Expected observation or refusal | Consumers | Local test | Final gate or pending evidence |
|---|---|---|---|---|---|
| A1 | 436 tracked documents without comments | Increase ITT above 60.22 on Mac. | Layout, PDF and scorer | Reduced positioned markup without comments at affected break or line width | Native Mac tracked-only cohort |
| A2 | Full tracked and controls | Improve full tracked ITT above the pinned baseline, report comments subset separately, preserve accepted and original semantics and unaffected hashes. | Word projections and PDF | Same source in three views plus independent comments-only control | Mac full tracked lane and deterministic harness |

## Test matrix

| Case | Modes or state combined | Expected observation | Wrong implementation rejected |
|---|---|---|---|
| C1 | 436 tracked documents without comments | Reduced positioned markup without comments at affected break or line width | Increase ITT above 60.22 on Mac. |
| C2 | Full tracked and controls | Same source in three views plus independent comments-only control | Improve full tracked ITT above the pinned baseline, report comments subset separately, preserve accepted and original semantics and unaffected hashes. |

## Rejected alternatives

Preserve the published measurements and independent Word checks. A synthetic reduction or a product-only score cannot qualify a publisher cohort.

## Test plan

| Timing | Category | Test | Asserts |
|---|---|---|---|
| local scoped | regression | A1 Reduced positioned markup without comments at affected break or line width | Increase ITT above 60.22 on Mac. |
| final sprint | differential | A1 Native Mac tracked-only cohort | Increase ITT above 60.22 on Mac. |
| local scoped | regression | A2 Same source in three views plus independent comments-only control | Improve full tracked ITT above the pinned baseline, report comments subset separately, preserve accepted and original semantics and unaffected hashes. |
| final sprint | differential | A2 Mac full tracked lane and deterministic harness | Improve full tracked ITT above the pinned baseline, report comments subset separately, preserve accepted and original semantics and unaffected hashes. |

**Test gate**: Beat the tracked-without-comments ITT of 60.22 on Mac using the same cohort. Improve full tracked-view ITT with separate evidence for comments and markup without comments. Preserve accepted and rejected projections and deterministic output in unaffected cases.

## HLD impact

`docs/hld/08-rendering-spec.md`, Word revision views and affected markup geometry.

## Risk routing

Layout, shared revision semantics and native oracle. Render paired views, compare positions and pagination, explain any bundled deterministic delta before moving the harness.

## Hash harness

Unchanged for unaffected inputs. Any intentional affected deterministic delta requires a scoped declaration and separate causal commit.

## Implementation checklist

- [ ] Locate exposed measured divergences. Specify exact layout contract for selected cause. Compare revision-only, comments and each unaffected view.
- [ ] Retain compact restart-safe provenance and remove regenerated local artifacts after recording evidence.

## Open questions

| ID | Affected F-IDs and A-IDs | Decision and recommendation | Status and answer/source |
|---|---|---|---|
| none | All | Approved sprint scope and thresholds already determine the product intent. | Exact case contracts and unavailable oracle evidence remain due where named above. |
