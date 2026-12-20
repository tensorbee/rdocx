# F-X433, Fix remaining conversion failures and clean pagination

**Status**: approved
**Sprint**: S99.2
**Size**: L
**Depends on**: F-X432

## Carry from S99.1

The user approved closing S99.1 on the verified work. F-X433 moves to
S99.2 with its existing Mac criteria. Preserve the benchmark pins and
scoped observations. Pending implementation and qualification remain due.

## Problem

The 0.18.0 rerun leaves one or zero ordinary conversion failures per lane/platform and 92 Mac or 109 Windows page-count mismatches on 442 clean documents.

## Spec reference

`docs/hld/08-rendering-spec.md`, Word layout compatibility rules and Word pagination and bounded page-range rendering. `docs/hld/14-development-backlog.md`, F-X433.

## Scope amendment

The user deferred native Windows qualification and Windows-specific fixes to
S114 (F-X440). S99.1 acceptance for this story is the Mac lane. Published
Windows measurements remain historical baseline evidence.

## Approach

Join missing PDF IDs across platforms and both views. Hold the font configuration fixed, classify each residual by first divergent break and use the highest measured independent cause to select code. Inspect existing layout and PDF via CLI layout --json, Document::layout_with_options, layout engine pagination and actual PDF output. Preserve source documents and bounded page-prefix agreement. No public defaults or signatures change.

## Consumer map

| Rule | Entry points and outputs | Shared provider and caller policy | Lifecycle stages compared |
|---|---|---|---|
| Conversion | CLI convert, PDF output, Document::layout_with_options | rdocx-cli::commands::convert and existing Word layout path | Open, layout, PDF, real page count |
| Pagination | Full Word setup and supported bounded page layouts | crates/rdocx-layout/src/paginator.rs and engine.rs | First differing break, later pages and controls |

## Behavior contracts and evidence

| Surface | Exact behavior | Primary source | Discriminating evidence |
|---|---|---|---|
| Converted and counted | Exit 0 requires a valid readable PDF with measured pages. Keep failure classes distinct and never relabel a missing PDF as a match. | Issue 456 and pinned ordinary report | Valid success, absent output and unchanged successful control |
| Pagination | For measured affected geometry, choose the exact rule from minimized retained case and Word page-break evidence. Full and supported prefix layouts agree for shared pages. | HLD 08 Word pagination and measured platform Word | Boundary just before and after the break, unchanged-page-count control |

## Dependency readiness

F-X432 is pending. Require its completed checkpoint and per-pair before/after layout results before attributing pagination changes.

## Acceptance criteria

| ID | Input or setup | Expected observation or refusal | Consumers | Local test | Final gate or pending evidence |
|---|---|---|---|---|---|
| A1 | Residual ordinary IDs | Aim for 1,000 valid PDFs on both Mac views. Record every residual by ID and cause. | CLI and PDF | One true RED/GREEN reduction for each diagnosed failure | Pinned ordinary convert_1000 on Mac |
| A2 | Clean 442 | Reduce counts below 92 and improve ITT above 62.95 on Mac. Hold-out or independent Word differential also improves. | Layout and scorer | First-break boundary and unaffected fixture | Independent native comparison and before/after clean cohort score |

## Test matrix

| Case | Modes or state combined | Expected observation | Wrong implementation rejected |
|---|---|---|---|
| C1 | Residual ordinary IDs | One true RED/GREEN reduction for each diagnosed failure | Aim for 1,000 valid PDFs on both Mac views. Record every residual by ID and cause. |
| C2 | Clean 442 | First-break boundary and unaffected fixture | Reduce counts below 92 and improve ITT above 62.95 on Mac. Hold-out or independent Word differential also improves. |

## Rejected alternatives

Preserve the published measurements and independent Word checks. A synthetic reduction or a product-only score cannot qualify a publisher cohort.

## Test plan

| Timing | Category | Test | Asserts |
|---|---|---|---|
| local scoped | regression | A1 One true RED/GREEN reduction for each diagnosed failure | Aim for 1,000 valid PDFs on both Mac views. Record every residual by ID and cause. |
| final sprint | differential | A1 Pinned ordinary convert_1000 on Mac | Aim for 1,000 valid PDFs on both Mac views. Record every residual by ID and cause. |
| local scoped | regression | A2 First-break boundary and unaffected fixture | Reduce counts below 92 and improve ITT above 62.95 on Mac. Hold-out or independent Word differential also improves. |
| final sprint | differential | A2 Independent native comparison and before/after clean cohort score | Reduce counts below 92 and improve ITT above 62.95 on Mac. Hold-out or independent Word differential also improves. |

**Test gate**: Aim for 1,000 valid PDFs in each Mac lane and report every residual separately. Reduce clean page-count mismatches below 92 on Mac and improve clean ITT above 62.95. Require a corresponding held-out or independent Word differential gain.

## HLD impact

`docs/hld/08-rendering-spec.md`, Word layout compatibility rules for the proved changes.

## Risk routing

Layout and pagination, external oracle. If an ordinary input requires a parser change, revise the plan to name exact placement and verify unmodelled bytes and child order first.

## Hash harness

Unchanged for unaffected inputs. Any intentional affected deterministic delta requires a scoped declaration and separate causal commit.

## Implementation checklist

- [ ] Join source case IDs and measured failures. Isolate independent causes and add reduced and unchanged controls. Rerun the fixed and held-out subsets.
- [ ] Retain compact restart-safe provenance and remove regenerated local artifacts after recording evidence.

## Open questions

| ID | Affected F-IDs and A-IDs | Decision and recommendation | Status and answer/source |
|---|---|---|---|
| none | All | Approved sprint scope and thresholds already determine the product intent. | Exact case contracts and unavailable oracle evidence remain due where named above. |
