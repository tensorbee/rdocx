# F-X435, Produce redlines that reopen in Word

**Status**: approved
**Sprint**: S99.1
**Size**: L
**Depends on**: F-X431

## Problem

Word scored only 176 of 200 written strict comparisons on each platform. Best effort produced 956 and Word scored 923 Mac and 927 Windows. Open, PDF export and accepted/rejected semantic recovery are different observations.

## Spec reference

`docs/hld/03-architecture.md`, Comparison source and analysis ownership. `docs/hld/04-opc-and-packaging.md`, Package integrity. `docs/hld/12-testing-strategy.md`, Ordinary Word comparison revision and graph controls. `docs/hld/14-development-backlog.md`, F-X435.

## Approach

Use the ordinary comparison generator's public CLI and Document::compare_with_options, with default and best-effort modes, fixed identity/time and independent application evidence. Group Word open failures separately from valid opens with missing score. Use publisher evidence for reported non-opening artifacts and construct ordinary schema-valid positive and negative reductions for diagnosed placement or relationship issues. Preserve untouched source and OOXML. Fix the common publishing condition only after evidence identifies it. No default or signature change.

Use F-X431's pinned denominator rule for published comparisons. Report both
the 1,000 nominal redline pairs and the platform-specific eligible count
(1,000 Mac and 998 Windows in the published edition). Assign zero to missing
candidates with a Word reference. Record absent references separately.

## Consumer map

| Rule | Entry points and outputs | Shared provider and caller policy | Lifecycle stages compared |
|---|---|---|---|
| Generation | CLI compare, Document::compare, compare_best_effort and compare_with_options | Comparison source ownership and package staging | Source bytes, strict output or refusal, best effort and save |
| Word | Open, export PDF, save and normal reopen, native Accept All/Reject All | Pinned Word builds and independent projections | Open, PDF and graph/content recovery |

## Behavior contracts and evidence

| Surface | Exact behavior | Primary source | Discriminating evidence |
|---|---|---|---|
| Publication integrity | Write existing OOXML ordered children under their exact elected owners, and keep each modeled incoming, outgoing and shared relationship from its actual part. Unchanged unmodelled XML remains verbatim. | HLD 04 Package integrity and HLD 03 physical source ownership | Package graph and both projected originals with still-supported case |
| Native stages | A Word-opened candidate can independently fail export or save/reopen. Keep distinct status per stage and require original/edited content on both projections. | Issue 456 reported 24 strict and 27 Windows best-effort open failures | Publisher rows and ordinary reopening control |

## Dependency readiness

F-X431 passed its reviewed local benchmark checkpoint at `c783d8dae`.
Its case-keyed publisher receipts separate generation and comparable native
PDF gaps, and its ordinary control opened and exported through Word.
Use publisher evidence for reported non-opening originals. Native evidence
for new ordinary controls remains due.

## Acceptance criteria

| ID | Input or setup | Expected observation or refusal | Consumers | Local test | Final gate or pending evidence |
|---|---|---|---|---|---|
| A1 | Reopen ordinary reduced cases | Any changed writer route opens in Word, renders and saves/reopens without repair. Accept All and Reject All recover expected edited and original stories respectively. | Strict and best effort, Word package | Reduced graph and existing positive control through CLI | Independent Mac/Windows Word open, PDF, normal reopen and native projections |
| A2 | Published scored counts | Raise strict above 176 on each platform and best effort above 923 Mac and 927 Windows, preserving previous valid outputs and identifying remaining stages. | Scorer and Word | One case record per original, with explicit zero for failures | Pinned redline_1000 and known ordinary publisher receipts |

## Test matrix

| Case | Modes or state combined | Expected observation | Wrong implementation rejected |
|---|---|---|---|
| C1 | Reopen ordinary reduced cases | Reduced graph and existing positive control through CLI | Any changed writer route opens in Word, renders and saves/reopens without repair. Accept All and Reject All recover expected edited and original stories respectively. |
| C2 | Published scored counts | One case record per original, with explicit zero for failures | Raise strict above 176 on each platform and best effort above 923 Mac and 927 Windows, preserving previous valid outputs and identifying remaining stages. |

## Rejected alternatives

Preserve the published measurements and independent Word checks. A synthetic reduction or a product-only score cannot qualify a publisher cohort.

## Test plan

| Timing | Category | Test | Asserts |
|---|---|---|---|
| local scoped | regression | A1 Reduced graph and existing positive control through CLI | Any changed writer route opens in Word, renders and saves/reopens without repair. Accept All and Reject All recover expected edited and original stories respectively. |
| final sprint | differential | A1 Independent Mac/Windows Word open, PDF, normal reopen and native projections | Any changed writer route opens in Word, renders and saves/reopens without repair. Accept All and Reject All recover expected edited and original stories respectively. |
| local scoped | regression | A2 One case record per original, with explicit zero for failures | Raise strict above 176 on each platform and best effort above 923 Mac and 927 Windows, preserving previous valid outputs and identifying remaining stages. |
| final sprint | differential | A2 Pinned redline_1000 and known ordinary publisher receipts | Raise strict above 176 on each platform and best effort above 923 Mac and 927 Windows, preserving previous valid outputs and identifying remaining stages. |

**Test gate**: Improve the Word-scored counts of 176 strict on both platforms and 923 Mac and 927 Windows best effort while retaining valid outputs. Verify successful Word open, render and repair-free save/reopen on new controls. Accept All and Reject All must recover the intended changed and original stories.

## HLD impact

`docs/hld/03-architecture.md`, Comparison source and analysis ownership. `docs/hld/04-opc-and-packaging.md`, Package integrity if emitting changed OOXML.

## Risk routing

XML creation and serialization, shared comparison semantics, native Word. During diagnosis pin the exact schema sequence and relationship owner for each affected placement before code.

## Hash harness

Unchanged for unaffected inputs. Any intentional affected deterministic delta requires a scoped declaration and separate causal commit.

## Implementation checklist

- [ ] Classify output stages and rank shared ordinary causes. Prove valid shape on a reduction and independent positive file. Test both mode branches and native reopen separately.
- [ ] Retain compact restart-safe provenance and remove regenerated local artifacts after recording evidence.

## Open questions

| ID | Affected F-IDs and A-IDs | Decision and recommendation | Status and answer/source |
|---|---|---|---|
| none | All | Approved sprint scope and thresholds already determine the product intent. | Exact case contracts and unavailable oracle evidence remain due where named above. |
