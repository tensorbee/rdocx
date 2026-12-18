# F-X423, Qualify seven header and footer frame cases in Word

**Status**: draft
**Sprint**: S98
**Size**: M
**Depends on**: F-X288

## Problem

F-X288 delivered bounded frame behavior. Its design records six original residuals up to 0.551202 pt and the off-page `frame-axis-text` footer. Issue #424 follow-up records the tall-header fix and leaves the seven-case native acceptance open.

## Spec reference

HLD08, ordinary header and footer frames. HLD12, original 0.5 pt and frame/flow observations. F-X288 design A1 to A6 and retained source receipts. Issue #424 body SHA-256 `c66665fffd68be5e4469d1557532f3cc30caadabf10f7b03b665a5683c4d9f83`, follow-up `7754208141`.

## Approach

Recover the original seven identified inputs and font proofs from the F-X288 campaign. Local `.claude/scratch/S96.1-design-inputs/rendering` is absent. F-X273 also names both original comparison packets under `.claude/scratch/S96-final-evidence/s96-release-freeze-20261108-1/native-refresh`. Authenticate recovered artifacts by source/member hashes. Establish the precise Word build and font inventory including the measured physical faces. Compare the exact same input at current integrated CLI and public layout. If a measured difference warrants a product fix, revise this plan with the causal invariant, affected consumers, bounded geometry policy and exact harness keys before changing source.

## S98 reconstructed diagnostic

The user requested generated evidence on 2026-12-18. The archived generator reconstructs the seven recorded anchor cases using Letter pages, the documented position and width, exact line height, and 11 pt Liberation Sans. The seven package hashes differ from the recorded originals. Word 16.115.3 build 26112915 opened all seven and produced local printing PDFs. The pinned `rdocx` 0.18.0 CLI produced deterministic PDFs from the identical packages. Six reconstructed cases had a 0.193192 pt maximum labelled frame-text bounding-box difference with Poppler 26.01.0. This is a text-paint measurement. The original frame-edge metric remains pending.

The reconstructed explicit-text footer produced on-page frame text in both outputs. Word placed `FLOW_TARGET` at x=72 pt and the product placed it at x=216 pt. The explicit `wrap="around"` control retained that difference. On the `wrap="none"` control the product placed the following text at x=72 pt and omitted the frame text, which remained visible in Word. The result discriminates current footer flow reservation and frame visibility. Scope an existing-caller diagnosis and an actual RED/GREEN regression around these cases before proposing a fix. Archive `.claude/scratch/S98-generated-native-evidence.zip`, F-X423 receipts. A423-1 and A423-2 still require source and measurement applicability review. A423-3 tall-header evidence remains valid at its recorded source.

Two one-attribute controls changed the authored offset to 0 twips or the declared height to 600 twips. Both passed the pinned SDK and positioned frame and following text at the same x72 and y761.6088 pt in Word. Product frame y differs by only 0.033192 pt, while following text stays at x216. This excludes an overflow-only or line-overlap-only explanation on the reconstructed source. The F-X288 historical native source showed actual wrapping, so a blanket removal is unqualified. The causal difference in package or active story policy still needs an independent discriminator. See F-X423 receipts in `.claude/scratch/S98-native-follow-up.zip`.

## Consumer map

| Rule | Entry points and outputs | Shared policy | Lifecycle |
|---|---|---|---|
| Final position | `rdocx-layout::engine`, `paginator`, native layout, Python layout, CLI PDF | One actual rectangle for frame paint, within-story text flow and applicable body reservation | Cold, fresh/held, edit and reopen |
| Control | Reporter tall header plus first/even/default and fitting footer controls | Actual selected placement | First body line and physical text observations |

## Behavior contracts and evidence

| Surface | Expected behavior | Reference | Evidence |
|---|---|---|---|
| Six edges | Absolute edge error at most 0.5 pt using the original frame measurement, including original anchor/axis shapes | F-X288 A1, prior absolute measurements and provenance | A423-1 |
| Explicit text footer | Finite visible frame contained on its original page and following-flow position within retained 0.5 pt criterion. Assert frame and following text captions exist once. | F-X288 A2 and admitted frame rectangle in engine | A423-2 |
| Tall header | All five lines paint above first body line and body positioning uses the actual selected header | Issue #424 body, F-X288 carries | A423-3 |

## Dependency readiness

F-X288 done in BACKLOG. Exact retained native inputs and metric joins remain pending locally.

## Acceptance criteria

| ID | Input | Expected | Consumers | Local evidence | Final evidence |
|---|---|---|---|---|---|
| A423-1 | `273-{header,footer}-frame-axis-{margin,omitted,page}`, six retained sources | Each expected native edge within 0.5 pt, fonts authenticated | Word, CLI PDF, native and Python layout | Existing selected-frame engine tests | Fresh same-source Word exports and geometry report |
| A423-2 | Retained `frame-axis-text` footer | On-page frame and correct following text flow within 0.5 pt | Word, CLI PDF and layout | `engine::tests::issue424_footer_wrapping_prepares_actual_bottom_anchored_flow` | Word/PDF text and bbox identity |
| A423-3 | Issue #424 original tall header | Body begins below all five lines, no collision | Python layout, engine, CLI | `engine::tests::issue424_the_first_body_fragment_starts_below_a_header_taller_than_the_top_margin` and `issue424_cli_layout_and_pdf_clear_five_spaced_normal_paragraphs_and_logo_table` | Word renderer control |

## Test matrix

| Case | Modes | Expected | Discriminates against |
|---|---|---|---|
| C1 | Exact text-anchored overflow beside fitting and other-anchor cases | Frame and flow agree in the measured domain | Universal clamp or paint-only fix |
| C2 | Selected variant, explicit long header, untouched control | Fresh/held/reopened actual placement agrees | Stale layout or incorrect unselected header reservation |

## Rejected alternatives

A different synthetic frame or a font substitution cannot answer the original metric.

## Test plan

| Timing | Category | Test | Assertions |
|---|---|---|---|
| Scoped | regression | `cargo test -p rdocx-layout --lib -- engine::tests::issue424_footer_wrapping_prepares_actual_bottom_anchored_flow --exact` and the named tall-header case | Existing controls on current source |
| Final | differential | Word Best for printing per F-X288, actual PDF export and physical-font/metric join for all seven, CLI deterministic PDF and SDK where applicable | Archive source, app/output identities and exact per-case observations |

**Test gate**: differential.

## HLD impact

- `docs/hld/12-testing-strategy.md` for qualification

Revisit HLD08 and HLD03 through design revision if a source fix is needed.

## Risk routing

External oracle, layout positions and shared consumers. Deterministic fonts, original source/metric hashes, full hash and golden checks. Declare the intended range before verification if the source needs repair.

## Hash harness

Ordinary deterministic outputs are expected to stay byte-identical on this draft route. Any identified behavior repair requiring a baseline delta must be explicitly declared and reviewed before updating the baseline.

## Implementation checklist

- [ ] Recover exact historical inputs and faces. Run existing local controls. Reserve the actual native comparison for final integrated source. If recovery fails, keep affected A-IDs pending.

The contract covers the named operations, imported states and public routes above. Pending tools and evidence remain due at the stated gate. A source diagnosis outside this contract requires a design revision before repair.

## Open questions

| ID | Affected F-IDs and A-IDs | Decision and recommendation | Status and answer |
|---|---|---|---|
| Q-S97-01 | All seven stories, all A-IDs | Keep all seven stories in S97 and allow extra time for native and reporter qualification. | Answered by the user on 2026-12-16, option A. Superseded for sprint placement on 2026-12-18 by the [S97 carry decision](../../docs/sprints/SPRINT_PLAN.md#sprint-s97-fillable-pdf-forms-and-word-issue-follow-ups). |
