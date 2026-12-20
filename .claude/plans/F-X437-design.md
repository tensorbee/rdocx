# F-X437, Qualify the integrated benchmark candidate and leaderboard rank

**Status**: approved
**Sprint**: S99.2
**Size**: M
**Depends on**: F-X433, F-X434, F-X436

## Carry from S99.1

The user approved closing S99.1 on the verified work. F-X437 moves to
S99.2 with its existing Mac criteria. Preserve the benchmark pins and
scoped observations. Pending implementation and qualification remain due.

## Problem

The ITT conversion objective is above 80 and first place on the comparable Mac leaderboard. Redline rank and native projections have separate denominators and eligibility.

## Spec reference

`docs/hld/12-testing-strategy.md`, Ordinary Word comparison revision and graph controls. `docs/hld/14-development-backlog.md`, F-X437.

## Scope amendment

The user deferred native Windows qualification and Windows-specific fixes to
S114 (F-X442). S99.1 acceptance for this story is the Mac lane. Published
Windows measurements remain historical baseline evidence.

## Approach

From exact integrated source, build the identified macOS executable. Replay the four frozen lanes and compare to the newest eligible results using the same frozen corpus, scoring implementation and platform baseline. Record binary digest, Word and scorer identities, coverage, score, controls and limitations. Rank remaining ordinary gaps from measured deltas. Keep a compact results receipt and leave public submission and badge changes pending the actual published evidence.

Use F-X431's pinned denominator rule for published comparisons. Report both
the 1,000 nominal redline pairs and the platform-specific eligible count
(1,000 Mac and 998 Windows in the published edition). Assign zero to missing
candidates with a Word reference. Record absent references separately.

## Consumer map

| Rule | Entry points and outputs | Shared provider and caller policy | Lifecycle stages compared |
|---|---|---|---|
| Conversion | CLI convert accepted and tracked with same binary and documented font inventory | F-X431 pinned manifests, scorer and comparison rule | Source, executable, PDF, ITT and comparable rank |
| Redline | CLI compare strict and best effort. Word open, render and projected subsets | F-X431 publication rule and F-X435/F-X436 native checks | Source, result graph, Word scores and projections |

## Behavior contracts and evidence

| Surface | Exact behavior | Primary source | Discriminating evidence |
|---|---|---|---|
| Conversion rank | Use full-corpus ITT on Mac. A score equal to 80 fails the threshold. A tie is disclosed with the comparable lanes and must satisfy the publisher's first-place rule. | Issue 456, numbered HLD F-X437 and pinned Mac report | Synthetic scoreboard tie, missing rows, cross-oracle rejection |
| Redline and publication | Report scored count and visual ITT separately from Accept All and Reject All, with 107/105 subset checks. Claims require independent replay. No external posting is implied. | Pinned reports and maintainer comment | Exclude calibration row from eligible rank |

## Dependency readiness

All three providers are pending. Run only after their completion checkpoints and integration so the release executable matches the candidate source.

## Acceptance criteria

| ID | Input or setup | Expected observation or refusal | Consumers | Local test | Final gate or pending evidence |
|---|---|---|---|---|---|
| A1 | Integrated conversion | The Mac lane exceeds 80 ITT mean and achieves first place. Capture independent rerun or record shortfall. | CLI convert and reporting | Recompute summaries from complete indexed rows, including zero accounting | Exact integrated candidate, native Word and independent rank rerun |
| A2 | Integrated redline | Record platform rank, generation, Word score and native accept/reject using published denominators. Capture benchmark inputs and remaining failure reasons. | Compare CLI, Word and scorer | Reconcile four native stage statuses and subset inclusion | Pinned Mac Word, deterministic harness and native evidence |

## Test matrix

| Case | Modes or state combined | Expected observation | Wrong implementation rejected |
|---|---|---|---|
| C1 | Integrated conversion | Recompute summaries from complete indexed rows, including zero accounting | The Mac lane exceeds 80 ITT mean and achieves first place. Capture independent rerun or record shortfall. |
| C2 | Integrated redline | Reconcile four native stage statuses and subset inclusion | Record platform rank, generation, Word score and native accept/reject using published denominators. Capture benchmark inputs and remaining failure reasons. |

## Rejected alternatives

Preserve the published measurements and independent Word checks. A synthetic reduction or a product-only score cannot qualify a publisher cohort.

## Test plan

| Timing | Category | Test | Asserts |
|---|---|---|---|
| local scoped | differential | A1 Recompute summaries from complete indexed rows, including zero accounting | The Mac lane exceeds 80 ITT mean and achieves first place. Capture independent rerun or record shortfall. |
| final sprint | differential | A1 Exact integrated candidate, native Word and independent rank rerun | The Mac lane exceeds 80 ITT mean and achieves first place. Capture independent rerun or record shortfall. |
| local scoped | differential | A2 Reconcile four native stage statuses and subset inclusion | Record platform rank, generation, Word score and native accept/reject using published denominators. Capture benchmark inputs and remaining failure reasons. |
| final sprint | differential | A2 Pinned Mac Word, deterministic harness and native evidence | Record platform rank, generation, Word score and native accept/reject using published denominators. Capture benchmark inputs and remaining failure reasons. |

**Test gate**: The conversion objective requires an ITT mean above 80 and first place on the comparable Mac leaderboard. Report any shortfall and retain per-document changes and deterministic harness results. An independent rerun must confirm any claimed published rank. Record the proposed upstream rerun settings for the maintainer and revisit the badge after published results.

## HLD impact

`docs/hld/12-testing-strategy.md`, ordinary Word benchmark qualification evidence.

## Risk routing

External oracle, published reporting and integrated evidence adoption. Tie build, archive and outcome receipts to the same source, run deterministic harness and use independent review.

## Hash harness

Unchanged. Measurement and evidence only.

## Implementation checklist

- [ ] Pin the integrated Mac binary and oracle setup. Reconcile platform results and accepted/rejected denominators. Run independent comparison and prepare rerun settings.
- [ ] Retain compact restart-safe provenance and remove regenerated local artifacts after recording evidence.

## Open questions

| ID | Affected F-IDs and A-IDs | Decision and recommendation | Status and answer/source |
|---|---|---|---|
| none | All | Approved sprint scope and thresholds already determine the product intent. | Exact case contracts and unavailable oracle evidence remain due where named above. |
