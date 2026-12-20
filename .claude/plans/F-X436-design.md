# F-X436, Expand comparison coverage with verified custody

**Status**: approved
**Sprint**: S99.2
**Size**: L
**Depends on**: F-X435

## Carry from S99.1

The user approved closing S99.1 on the verified work. F-X436 moves to
S99.2 with its existing Mac criteria. Preserve the benchmark pins and
scoped observations. Pending implementation and qualification remain due.

## Problem

The report groups strict refusals into 418 related-story shell mismatches, 133 edited-story postcondition mismatches and 45 parsing failures. Counts are published reasons, and unique supported pairs need to be identified.

## Spec reference

`docs/hld/03-architecture.md`, Comparison source and analysis ownership. `docs/hld/04-opc-and-packaging.md`, Package integrity. `docs/hld/12-testing-strategy.md`, Ordinary Word comparison revision and graph controls. `docs/hld/14-development-backlog.md`, F-X436.

## Scope amendment

The user deferred native Windows qualification and Windows-specific fixes to
S114 (F-X441). S99.1 acceptance for this story is the Mac lane. Published
Windows measurements remain historical baseline evidence.

## Approach

Rank distinct ordinary cases for related story shells, edited-story postcondition and ordinary OOXML read failures. Read comparison.rs compare_with_options, compare_story_part, compare_owned_story and compare_best_effort_fallback. Identify exact supported owner and payload variants from minimized case and source spec before expanding. Keep each unsupported class checked, preserve both source documents and physical relationship custody. No default mode, flag or API changes.

Use F-X431's pinned denominator rule for published comparisons. Report both
the 1,000 nominal redline pairs and the platform-specific eligible count
(1,000 Mac and 998 Windows in the published edition). Assign zero to missing
candidates with a Word reference. Record absent references separately.

## Consumer map

| Rule | Entry points and outputs | Shared provider and caller policy | Lifecycle stages compared |
|---|---|---|---|
| Strict compare | Document::compare and compare_with_options and CLI compare default | Physical related-story selection and comparison postconditions | Source ownership, staged serialization, Word open and both projections |
| Best effort | Document::compare_best_effort, compare_best_effort_fallback and CLI --best-effort | Existing reduced policy with disclosures | Logical contents, rendered visual score and fallback control |

## Behavior contracts and evidence

| Surface | Exact behavior | Primary source | Discriminating evidence |
|---|---|---|---|
| Related shells | An eligible changed story must resolve owner and graph uniquely in both directions, with original and edited semantics after reject and accept. Ambiguous or unsupported shapes continue checked strict refusal. | HLD 03 source ownership and current comparison.rs routes | Positive one owner, ordinary multi-owner neighbor and unsupported variant |
| Postcondition | Same actual logical result after serialization, Word reload and accept/reject. Preserve unmodelled bytes on unaffected parts. | HLD 04 and current checked comparison postconditions | Matched, missing and deliberately different ordinary cases |

## Dependency readiness

F-X435 is pending. Require its completed checkpoint and protect the installed Word reopening controls when measuring the refusal classes. Verify any S99 operation actually exists and is applicable to the particular case.

## Acceptance criteria

| ID | Input or setup | Expected observation or refusal | Consumers | Local test | Final gate or pending evidence |
|---|---|---|---|---|---|
| A1 | Strict coverage and ITT | Increase beyond 200 written and 176 scored on Mac with positive ITT. Verify forward and reverse semantics and checked unsupported refusals. | Strict API and CLI | Generated related-story shell/control matrix and bidirectional projections | Pinned ordinary redline cohort and Word reopen |
| A2 | Best effort visual | Exceed 40.77 on Mac without loss of logical story contents. | Best effort API and CLI | Same reduction and unaffected best-effort control | Both pinned Mac Word redline lanes and accepted/rejected evidence |

## Test matrix

| Case | Modes or state combined | Expected observation | Wrong implementation rejected |
|---|---|---|---|
| C1 | Strict coverage and ITT | Generated related-story shell/control matrix and bidirectional projections | Increase beyond 200 written and 176 scored on Mac with positive ITT. Verify forward and reverse semantics and checked unsupported refusals. |
| C2 | Best effort visual | Same reduction and unaffected best-effort control | Exceed 40.77 on Mac without loss of logical story contents. |

## Rejected alternatives

Preserve the published measurements and independent Word checks. A synthetic reduction or a product-only score cannot qualify a publisher cohort.

## Test plan

| Timing | Category | Test | Asserts |
|---|---|---|---|
| local scoped | regression | A1 Generated related-story shell/control matrix and bidirectional projections | Increase beyond 200 written and 176 scored on Mac with positive ITT. Verify forward and reverse semantics and checked unsupported refusals. |
| final sprint | differential | A1 Pinned ordinary redline cohort and Word reopen | Increase beyond 200 written and 176 scored on Mac with positive ITT. Verify forward and reverse semantics and checked unsupported refusals. |
| local scoped | regression | A2 Same reduction and unaffected best-effort control | Exceed 40.77 on Mac without loss of logical story contents. |
| final sprint | differential | A2 Both pinned Mac Word redline lanes and accepted/rejected evidence | Exceed 40.77 on Mac without loss of logical story contents. |

**Test gate**: Increase strict's 200 written and 176 scored redlines on Mac, with a positive ITT change and verified forward and reverse semantics. Raise best-effort visual ITT above 40.77 on Mac without loss of logical story content. Preserve checked refusal for unsupported strict inputs. Any case requiring a separate unfinished S99 provider waits for that provider.

## HLD impact

`docs/hld/03-architecture.md`, Comparison source and analysis ownership. `docs/hld/04-opc-and-packaging.md`, Package integrity for any changed serialization.

## Risk routing

XML and relationship custody, shared semantic publication and native oracle. Bind exact XML parents for selected ordinary semantics, verify ordered children and raw preserved bytes, and verify native reopen and projections.

## Hash harness

Unchanged for unaffected inputs. Any intentional affected deterministic delta requires a scoped declaration and separate causal commit.

## Implementation checklist

- [ ] Count pair-level refusal groups. Pin exact eligible variants. Trace publication and postcondition routes. Verify both modes and both projected directions.
- [ ] Retain compact restart-safe provenance and remove regenerated local artifacts after recording evidence.

## Open questions

| ID | Affected F-IDs and A-IDs | Decision and recommendation | Status and answer/source |
|---|---|---|---|
| none | All | Approved sprint scope and thresholds already determine the product intent. | Exact case contracts and unavailable oracle evidence remain due where named above. |
