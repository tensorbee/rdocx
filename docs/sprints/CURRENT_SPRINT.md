# Current Sprint, S96.2

**Milestone**: X contribution and issue repair, ahead of the remaining M24 and AcroForm feature work.

**Goal**: complete the 21 unfinished stories carried from S96.1 with their preserved designs, workers, source and evidence, together with the December 2026 GitHub intake stories (`F-X411`, `F-X412`, `F-X413a` through `F-X413e` under umbrella `F-X413`, and `F-X414` through `F-X416`, from Issues #456 and #457 and PRs #458 and #459), targeting top rank on the `neurotic_docx_bench` 2026-12 leaderboard. Discharge the 163 user-deferred S96.1 final-gate riders (`Q-S961-INT-4361`) and resolve the hosted Windows SemVer row failure, then land the `0.18.0` stable and `0.16.0` incubating version bump (`F-X321`) ahead of separate `/release` approval. No publication is authorized by opening this sprint.

## Spec references

- `docs/hld/03-architecture.md`, for Word and PowerPoint ownership, caching, comparison custody, bounded unchanged-block work and retained history.
- `docs/hld/04-opc-and-packaging.md`, for Source/resource limits, retained-content namespace scope, ruby/template serialization and preserved package ownership.
- `docs/hld/05-drawingml-model.md`, for DrawingML shape extents, degenerate lines and EMF clipping paths (`F-X411`, `F-X412`).
- `docs/hld/06-presentationml-model.md`, for PresentationML `p:sp` zero-extent shape handling (`F-X411`).
- `docs/hld/08-rendering-spec.md`, for Word body baseline layout (`F-X322`), ruby rendering (`F-X358`) and PDF/EMF raster output (`F-X412`, `F-X413`).
- `docs/hld/09-charts-spec.md`, for typed chart axes, log scaling, crossing, fonts, legend placement, per-series styling, markers and trendlines (`F-X414`, `F-X415`).
- `docs/hld/10-bindings-spec.md`, for Native, Python, CLI and WASM consumers, rich header/footer/bookmark/field facade methods (`F-X416`) and versioned binding contracts (`F-X321`).
- `docs/hld/12-testing-strategy.md`, for memory/RSS qualification (`F-X286`), bounded edit-work gates (`F-X394`), benchmark triage (`F-X413`), native/SDK oracles and final-gate rider closure (`Q-S961-INT-4361`).
- `docs/hld/14-development-backlog.md`, for the 21 carried story definitions, December 2026 intake (`F-X411` through `F-X416`, `Q-S961-INT-4360`) and deferred rider ledger (`Q-S961-INT-4361`).
- `docs/hld/15-build-and-toolchain.md`, for the `0.18.0`/`0.16.0` release family bump (`F-X321`), process snapshot qualification (`F-X377`), archive limits and three-host SemVer compatibility gates.

## The wave

| F-ID | Title | Size | Status | Owner |
|------|-------|------|--------|-------|
| F-X355 | Give retained-content publication the final modeled-owner namespace scope | M | done | - |
| F-X362 | Borrow qualified template inventory Source ranges without duplicate materialization | M | done | - |
| F-X405 | Preserve current Body ownership through empty nested template results | M | done | - |
| F-X353 | Align template copy field credits with XML spans and quoted switches | M | done | - |
| F-X333 | Credit template range header copies in the scoped Field work ledger | S | done | - |
| F-X336 | Render a scalar beside a field in a header or footer template range | S | done | - |
| F-X338 | Expand template ranges owned by a text box | S | done | - |
| F-X339 | Evaluate loop variables inside notes and comments of a template range | S | done | - |
| F-X352 | Render nested template ranges whose inner array is empty | S | done | - |
| F-X346 | Expand template ranges that hold legacy form fields | S | done | - |
| F-X350 | Render templates that hold argument-free complex and simple fields | S | done | - |
| F-X358 | Place ruby under its actual run owner and retain its imported base text | L | done | - |
| F-X345 | Write ruby text in Markdown conversion | S | done | - |
| F-X374 | Preserve companion ownership in Native document insertion | L | done | - |
| F-X387 | Track supported run formatting changes within protected owners | L | done | - |
| F-X384 | Preserve equivalent split text within controls fields and text boxes | L | done | - |
| F-X322 | Close the Word body baseline residuals at 11 and 24 pt | M | done | - |
| F-X377 | Qualify read-only process snapshots without setuid ownership assumptions | S | done | - |
| F-X394 | Bound saved-body edit work across qualified unchanged blocks | XL | done | - |
| F-X286 | Qualify and reduce memory footprint and retained history | L | done | - |
| F-X411 | Render zero-height and zero-width shapes as degenerate lines in PowerPoint | S | done | - |
| F-X412 | Support EMF clipping paths and regions in the oxml-pdf EMF player | M | done | - |
| F-X413a | Reproduce neurotic_docx_bench 2026-12 baseline and fix all 11 conversion failures | M | done | - |
| F-X413b | Close all 15 penalized hostile-input cells on neurotic_docx_bench bombs_2612 | L | done | - |
| F-X413c | Close clean-document layout, font-metric and pagination gaps on convert_1000 | XL | done | - |
| F-X413d | Match Word tracked-changes and comment-balloon PDF rendering on convert_1000 | L | done | - |
| F-X413e | Qualify rdocx-cli compare, accept and reject on redline_1000 and bombs_2612 | L | done | - |
| F-X413 | Reach top rank on neurotic_docx_bench 2026-12 across conversion, hostile inputs and redlines | M | done | - |
| F-X414 | Expose chart axis log scaling, crossing position, rounded corners, fonts and legend placement | M | done | - |
| F-X415 | Add typed per-series chart styling, markers and native trendlines | L | done | - |
| F-X416 | Expose rich headers and footers, paragraph bookmarks, field-char runs and left borders on the Word facade | M | done | - |
| F-X417 | Reach 100 percent validator detection with zero valid-control false alarms across rdocx and rpptx | M | done | - |
| F-X418 | Close remaining chart, frame, TOC render and Word thumbnail grid gaps | L | done | - |
| F-X419 | Accelerate Word and PowerPoint document creation, Python editing, read and accept hot paths | L | done | - |
| F-X420 | Early-stop prefix pagination for bounded page-range Word rendering | M | done | - |
| F-X421 | Support Word comparison across renumbered heading bookmarks and shifted footnote IDs | M | done | - |
| F-X321 | Move the stable family to 0.18.0 and the incubating family to 0.16.0 | S | done | - |

## Sequencing note

Rows are listed in dependency order, not F-ID order.

- **Template and namespace foundations first**: `F-X355` (retained-content namespace scope) and `F-X362` (borrowed template inventory ranges) precede `F-X346`, `F-X353` and `F-X405`. `F-X405` and `F-X339` precede `F-X352` (empty inner array in nested template ranges). `F-X353` precedes `F-X333`, which precedes `F-X336`. `F-X346` (legacy form fields in template ranges) and `F-X336` (related template field and scalar ownership) precede `F-X350` (argument-free fields).
- **Ruby ownership before Markdown export**: `F-X358` establishes run-level ruby ownership and precedes `F-X345` (ruby text in Markdown conversion).
- **Protected-owner comparison and performance chain**: `F-X387` (run formatting within protected owners) precedes `F-X384` (equivalent split text inside controls, fields and text boxes) and feeds `F-X394` (Issue #455 bounded saved-body edit work across unchanged blocks). `F-X286` (memory footprint and RSS qualification, owning the 26 carried memory/RSS rider checks from S96.1) qualifies the final integrated state after structural and allocation changes land.
- **December 2026 GitHub intake**: `F-X411` (PR #458), `F-X412` (PR #459), `F-X413a` (Issue #456 baseline and 11 conversion failures) and `F-X416` (Issue #457 Word facade) are independent of one another and can run in parallel once designed. For the `neurotic_docx_bench` #1 leaderboard chain, `F-X413a` precedes `F-X413b` (hostile-input `bombs_2612`) and `F-X413c` (clean layout, font metrics and pagination, decoupled from `F-X322` pending Word 16.115 GUI `Carlito` capture), `F-X413c` precedes `F-X413d` (tracked-changes and comment-balloon PDF rendering), `F-X413a`, `F-X413b`, `F-X384` and `F-X387` precede `F-X413e` (`redline_1000` and `bombs_2612` redline qualification), and umbrella `F-X413` closes only after all five children complete. `F-X414` precedes `F-X415` because both extend `ChartData` and `oxml-chart` series serialization.
- **Downstream competitive benchmark intake (`F-X417` through `F-X421`, Q-S962-INT-1)**: `F-X417` (validator 100 percent and prevention parity), `F-X418` (`pptxgenjs` 3rd `c:axId`, combo bar+line charts, `w:framePr`, cached TOC render fidelity and Word contact-sheet thumbnail grid), `F-X419` (Word/PowerPoint creation, Python edit/comment, read and accept hot-path acceleration, complementing `F-X394`), `F-X420` (early-stop prefix pagination for bounded `--pages` renders) and `F-X421` (comparison across renumbered heading bookmarks and shifted footnote IDs, closing `#453` and `#430`) are independent of one another and land before `F-X286` and `F-X321`.
- **Release family version bump last**: `F-X321` (`0.18.0` stable and `0.16.0` incubating) lands after `F-X411` through `F-X421` and every other API-changing story so the minor bump, README version carriers, package dry runs and three-host SemVer union cover the complete S96.1 plus S96.2 public surface.
- **Carried worker reconciliation**: the 5 carried worktrees (`rdocx-s961-f-x338-codex`, `rdocx-s961-f-x358-codex`, `rdocx-s961-f-x374-codex`, `rdocx-s961-f-x387-codex`, `rdocx-s961-f-x405-codex`) and existing designs retain their preserved status and must be reconciled against `main` (`82495fd3f`) without history rewrite or forced Git.

## Definition of done for this sprint

- Every F-ID in the wave has an approved design plan, discriminating RED/GREEN tests, clean independent `/microscope` review and reconciled HLD and tracker entries (`BACKLOG.md`, `AS_BUILT.md`, `SPRINT_TRACKER.md`).
- Full `/verify --full` passes on the integrated `sprint/s96.2` tree: formatting, strict Clippy (including `rpptx` no-default, CLI and `default-template`), full workspace tests, `oxml-layout --no-default-features`, WASM targets, `cargo doc`, `readme_doctests.py`, `hash_harness.py --check`, `golden_png_harness.py --check`, `prose_check.py`, `sync_agent_skills.py --check`, `scripts.test_sprint_workflow`, `cargo deny check` and local patched `cargo publish --workspace --dry-run` (all 22 publishable crates <= 10 MiB).
- `F-X286` closes memory, RSS and retained-history qualification, and the 163 deferred S96.1 final-gate riders (`Q-S961-INT-4361`) plus the hosted Windows SemVer compatibility row are resolved or explicitly accounted for.
- `F-X321` completes the `0.18.0` stable and `0.16.0` incubating version bump and preflight checks, and `/sprint-review S96.2` concludes with zero blocking findings. Publication remains separate under `/release` after `/close-sprint S96.2`.

On 2026-12-15 the user approved carrying the overall conversion ITT target above 80 (F-X413 A1 and F-X413d A3), the clean-document page-count mismatch total (F-X413c A2), the tracked-without-comments score (F-X413d A2) and the Word-rendered redline visual score (F-X413e A1) to the post-release benchmark rerun. HLD 12 records 1,000 of 1,000 conversions, the measured visual improvement in three cohorts and the semantic accept/reject results. The four pending observations and the badge decision keep [#456](https://github.com/tensorbee/rdocx/issues/456) open.
