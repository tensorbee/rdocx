# F-X423, Qualify seven header and footer frame cases in Word

**Status**: completed
**Sprint**: S98
**Size**: M
**Depends on**: F-X288

## Problem

F-X288 delivered bounded frame behavior. Its design records six original residuals up to 0.551202 pt and the off-page `frame-axis-text` footer. Issue #424 follow-up records the tall-header fix and leaves the seven-case native acceptance open.

## Spec reference

HLD08, ordinary header and footer frames. HLD12, original 0.5 pt and frame/flow observations. F-X288 design A1 to A6 and retained source receipts. Issue #424 body SHA-256 `c66665fffd68be5e4469d1557532f3cc30caadabf10f7b03b665a5683c4d9f83`, follow-up `7754208141`.

## Approach

Recover the original seven identified inputs and font proofs from the F-X288 campaign. Local `.claude/scratch/S96.1-design-inputs/rendering` is absent. F-X273 also names both original comparison packets under `.claude/scratch/S96-final-evidence/s96-release-freeze-20261108-1/native-refresh`. Authenticate recovered artifacts by source/member hashes. Establish the precise Word build and font inventory including the measured physical faces. Compare the exact same input at current integrated CLI and public layout. If a measured difference warrants a product fix, revise this plan with the causal invariant, affected consumers, bounded geometry policy and exact harness keys before changing source.

### Approved S98 own-footer flow correction

Changing only the resolved settings value from compatibility mode 14 to 15 moved Word's following-text origin from x72 to x216 pt. The frame and body boxes remained identical across the pair. Word's absent-settings reconstruction also uses x72. Current product uses x216 in all three. The 0.787291 pt modern right word-box residual stays open under the original measurement criteria. [MS-DOCX compatibilityMode](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-docx/90138c4d-eb18-4edc-aa6c-dfb799cb1d0d) records persisted modes 11, 12, 14 and 15. Direct native observations cover absent, 14 and 15.

Reuse `Document::build_layout_input`'s mode decision carried by `LayoutInput::legacy_table_positioning`. The existing true value selects both legacy table positioning and this qualified footer behavior. Keep the public field and signatures, exact-name/URI matching, numeric processing, default authored mode 15 and current absent or legacy classification. Carry the Boolean once in private `HeaderFooterSemantics` after story-variant lookup. Feed each ordinary and stabilized pagination candidate the same policy. Skip only the qualified explicit-text footer's own-story reservation in legacy mode. Modern reservation, body obstacles, frame placement and painting still use the existing prepared rectangle. Other anchors, unrelated furniture and modern F-X288 controls retain their behavior.

The final gate compares the same reconstructed cases in Word, CLI, Python and Rust, retaining the original 0.5 pt measure. Keep the original seven measurement requirements open where fidelity cannot be demonstrated. The compatibility pair, Word PDFs and mode evidence are retained in `.claude/scratch/S98-later-native-controls.zip`.

## S98 reconstructed diagnostic

The user requested generated evidence on 2026-12-18. The archived generator reconstructs the seven recorded anchor cases using Letter pages, the documented position and width, exact line height, and 11 pt Liberation Sans. The seven package hashes differ from the recorded originals. Word 16.115.3 build 26112915 opened all seven and produced local printing PDFs. The pinned `rdocx` 0.18.0 CLI produced deterministic PDFs from the identical packages. Six reconstructed cases had a 0.193192 pt maximum labelled frame-text bounding-box difference with Poppler 26.01.0. This is a text-paint measurement. The original frame-edge metric remains pending.

The reconstructed explicit-text footer produced on-page frame text in both outputs. Word placed `FLOW_TARGET` at x=72 pt and the product placed it at x=216 pt. The explicit `wrap="around"` control retained that difference. On the `wrap="none"` control the product placed the following text at x=72 pt and omitted the frame text, which remained visible in Word. The result discriminates current footer flow reservation and frame visibility. Scope an existing-caller diagnosis and an actual RED/GREEN regression around these cases before proposing a fix. Archive `.claude/scratch/S98-generated-native-evidence.zip`, F-X423 receipts. A423-1 and A423-2 still require source and measurement applicability review. A423-3 tall-header evidence remains valid at its recorded source.

The reviewed compatibility build rerendered all seven reconstructed sources. Word and the deterministic CLI place `FLOW_TARGET` at x=72 pt in every case. The labelled frame-text boxes differ by at most 0.193192 pt in six cases and 0.089425 pt for the explicit-text footer. The 0.787291 pt right following-text edge difference occurs in all seven. The source and output hashes and Poppler 26.01.0 word boxes are in `.claude/scratch/S98-Word-PDF-controls.zip`. These are word boxes on reconstructed inputs. The original same-source frame-edge and exact-font comparisons remain open.

The seven native PDF text streams apply a `TJ` adjustment of 74 units between `T` and `A` in `FLOW_TARGET`. The deterministic CLI uses no pair adjustment for that run when `w:kern` is absent. The bundled and locally installed Liberation Sans files share the same SHA-256. HarfBuzz 14.4.0 measures a 152/2048 em kerning change for the pair. Adding `<w:kern w:val="0"/>` to the explicit-text footer's following run in a diagnostic copy reduces the right-edge difference from 0.787291 pt to 0.029115 pt and leaves the left edge unchanged. The report, modified source and PDF are in `.claude/scratch/S98-F-X423-kerning-attribution.zip`. The original input and frame acceptance obligations remain due.

Two one-attribute controls changed the authored offset to 0 twips or the declared height to 600 twips. Both passed the pinned SDK and positioned frame and following text at the same x72 and y761.6088 pt in Word. Product frame y differs by only 0.033192 pt, while following text stays at x216. This excludes an overflow-only or line-overlap-only explanation on the reconstructed source. The F-X288 historical native source showed actual wrapping, so a blanket removal is unqualified. The causal difference in package or active story policy still needs an independent discriminator. See F-X423 receipts in `.claude/scratch/S98-native-follow-up.zip`.

## Consumer map

| Rule | Entry points and outputs | Shared policy | Lifecycle |
|---|---|---|---|
| Final position | `rdocx-layout::engine`, `paginator`, native layout, Python layout, CLI PDF | One actual rectangle for frame paint, within-story text flow and applicable body reservation | Cold, fresh/held, edit and reopen |
| Compatibility | Settings, `Document::build_layout_input`, private footer assembly and pagination | Existing compatibility classification controls the scoped own-footer reservation | Absent, 14 and 15. Reopen same source, change mode with same footer owner and compare held/cold layout |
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
| A423-1 | Six rebuilt margin, omitted and page anchor controls | Confirm the frame remains visible and record its text boxes using the same input in Word and the deterministic CLI | Word, CLI PDF and native layout | Existing selected-frame engine tests | F-X430 retains the original six sources, authenticated fonts and native frame edges within 0.5 pt |
| A423-2 | Rebuilt explicit-text footer and the settings-only mode pair | Keep frame text on the page once and match Word following-text x at 72 pt in legacy mode and 216 pt in mode 15. Preserve the body obstacle and frame placement | Word, CLI PDF and layout | `engine::tests::issue424_footer_wrapping_prepares_actual_bottom_anchored_flow` | F-X430 retains the original explicit-text footer, full following text flow within 0.5 pt and exact-font cross-consumer checks |
| A423-3 | Issue #424 original tall header | Body begins below all five lines, no collision | Python layout, engine, CLI | `engine::tests::issue424_the_first_body_fragment_starts_below_a_header_taller_than_the_top_margin` and `issue424_cli_layout_and_pdf_clear_five_spaced_normal_paragraphs_and_logo_table` | Word renderer control |
| A423-4 | Rebuilt footer in absent, 14 and 15 modes | Only qualified own-story flow changes by its actual frame width. Frame and body placement remain stable | Native, CLI and Python | Position, mode-only cache and package RED/GREEN controls | Same-source Word and product output |

## Test matrix

| Case | Modes | Expected | Discriminates against |
|---|---|---|---|
| C1 | Exact text-anchored overflow beside fitting and other-anchor cases | Frame and flow agree in the measured domain | Universal clamp or paint-only fix |
| C2 | Selected variant, explicit long header, untouched control | Fresh/held/reopened actual placement agrees | Stale layout or incorrect unselected header reservation |
| C3 | Modes 14 and 15, identical physical story, fitting and wider frames | Legacy keeps original flow x. Modern flow uses the actual frame width. Paint and body obstacles agree | Conditional clamp, unconditional wrap removal or stale compatibility selection |

## Rejected alternatives

A different synthetic frame or a font substitution cannot answer the original metric.

## Test plan

| Timing | Category | Test | Assertions |
|---|---|---|---|
| Scoped | regression | `cargo test -p rdocx-layout --lib -- engine::tests::issue424_footer_wrapping_prepares_actual_bottom_anchored_flow --exact` and the named tall-header case | Existing controls on current source |
| Scoped | regression | New legacy/modern test in the existing engine carrier and mode cases in the existing rdocx integration binary | Actual Base RED for legacy x, GREEN for all modes, modern geometry retained and same-owner cached layout observed |
| Final | differential | Word Best for printing per F-X288, actual PDF export and physical-font/metric join for all seven, CLI deterministic PDF and SDK where applicable | Archive source, app/output identities and exact per-case observations |

**Test gate**: differential.

## HLD impact

- `docs/hld/08-rendering-spec.md`, footer own-story reservation and compatibility.
- `docs/hld/12-testing-strategy.md`, mode discriminator and native qualification.

## Risk routing

External oracle, layout positions and shared consumers. Deterministic fonts, original source/metric hashes, full hash and golden checks. Declare the intended range before verification if the source needs repair.

## Hash harness

Only qualified legacy explicit-text footer flow should change. Identify any affected cases before baseline review. Declare and review any intentional delta independently.

## Implementation checklist

- [x] Reproduce the legacy position difference at Base, fix the one prepared reservation policy and pass the compatibility, modern and lifecycle controls.
- [x] Apply the two HLD sections and obtain scoped verification and independent microscope.
- [x] Verify the bounded footer-flow repair on the rebuilt inputs, compatibility pair and existing installed-binding and Rust controls. Run the integrated deterministic and full sprint checks. F-X430 retains original source and physical font authentication, the 0.5 pt frame-edge and following-flow measurements, and the 0.787291 pt text-box diagnostic.

The contract covers the named operations, imported states and public routes above. Pending tools and evidence remain due at the stated gate. A source diagnosis outside this contract requires a design revision before repair.

## Open questions

| ID | Affected F-IDs and A-IDs | Decision and recommendation | Status and answer |
|---|---|---|---|
| Q-S97-01 | All seven stories, all A-IDs | Keep all seven stories in S97 and allow extra time for native and reporter qualification. | Answered by the user on 2026-12-16, option A. Superseded for sprint placement on 2026-12-18 by the [S97 carry decision](../../docs/sprints/SPRINT_PLAN.md#sprint-s97-fillable-pdf-forms-and-word-issue-follow-ups). |

## Approved S98 close scope

S98 verifies the reviewed legacy compatibility flow fix on reconstructed inputs and same-input mode-only Word controls. F-X430 retains the original seven inputs, exact fonts, physical frame-edge and explicit following-flow thresholds, and the original Word, CLI, Rust and Python comparisons. Issue #424 remains open for that evidence. The user approved this carry.
