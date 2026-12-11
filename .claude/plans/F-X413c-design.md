# F-X413c, Close clean-document layout, font-metric and pagination gaps on convert_1000

**Status**: approved
**Sprint**: S96.2
**Size**: XL
**Depends on**: F-X413a, F-X322

## Problem

On `neurotic_docx_bench` 2026-12 `convert_1000`, `rdocx 0.17.0` scores `55.97` on the `442` clean documents (no comments, no tracked changes), trailing `#1` `docx-editor-2.42.1-best-effort` (`85.12`) by `29.15` points and `#2` `jubarte-0.21.0` (`81.20`) by `25.23` points. Across the `905` documents that already match page count, `rdocx` averages Jaccard `0.281` vs `0.705`, SSIM `0.430` vs `0.827` and text-boundary `0.572` vs `0.817`, while `84` documents mismatch page count (`76` produce fewer pages than Word, `8` produce more) and Page 2+ scores fall from `60.97` (Page 1) to `49.30` due to vertical drift.

Because clean-document layout and pagination drive every downstream subset (tracked and commented pages inherit the same body, table, header/footer and font metrics), closing this `29`-point gap is the primary requirement to reach `#1` overall (`> 80.0` ITT mean).

## Spec reference

- `docs/hld/08-rendering-spec.md`, "Finite Word compatibility shaping and body metrics", "Tables", "Word section geometry and page numbering" and "Word first-line indent".
- `docs/hld/12-testing-strategy.md`, "The Word render fidelity gate" and "Finite Word compatibility metric qualification".

## Approach

Execute a measured, data-driven layout parity campaign against the `F-X413a` post-fix baseline on `convert_1000` (using stratified diagnostic subsets during iteration and cleaning up temporary PDFs/PNGs after every pass per the `/microscope` `hygiene` rule):

1. **Per-document gap decomposition**:
   - Cluster the lowest-scoring `clean__*` and `diff_pages` documents in `convert_1000` by root cause (font substitution / metric mismatch, line-height / baseline / paragraph-spacing accumulation, table column/row height and auto-fit geometry, list numbering and hanging indents, floating/inline images and headers/footers).
   - Prioritize fixes by total ITT-point impact across all `1,000` documents rather than overfitting individual files.
2. **Core layout & font-metric fixes (`crates/oxml-layout`, `crates/rdocx-layout`)**:
   - Build directly on `F-X322` (closing 11 pt and 24 pt body baseline residuals) to eliminate vertical line-pitch accumulation across Pages 1 through N.
   - Audit font fallback & metric tables in `crates/oxml-layout/src/font.rs:4644-4665` (e.g., `Calibri`/`Carlito`, `Times New Roman`/`Liberation Serif`, `Arial`/`Liberation Sans`, `Cambria`/`Caladea`, `Georgia`/`Gelasio`, `Segoe UI`/`Selawik`, `Aptos` / Office 2024 default theme font) and line-height calculation (`winAscent`/`winDescent`, `lineRule="auto"` vs `exact`/`atLeast`, contextual spacing, table-cell default spacing).
   - Fix the top table-layout, list-indent, header/footer clearance and pagination-break divergences driving the `76` under-paginated documents.
3. **Deliberate baseline stewardship**:
   - Every behavioral layout change that intentionally moves any of the `49` deterministic hash-harness or golden-PNG baselines lands as its own explicitly justified commit with exact before/after delta review (`Q-S962-08`), never folded into unrelated edits.
   - If the XL work naturally splits into distinct high-leverage subsystems (e.g., font/line-height metrics vs table/float geometry), split cleanly via lettered children per `.claude/WORKFLOW.md` rather than writing an unreviewable monolith.

## Consumer map

| Rule | Entry points and outputs | Shared provider and caller policy | Lifecycle stages compared |
|---|---|---|---|
| Clean Word layout, font metrics, tables and pagination | `rdocx_layout::layout_document`, `oxml_layout::FontManager`, `Document::to_pdf`, `Document::render_pages`, `rdocx-cli convert`, `rdocx-py` | `oxml-layout` owns font metrics and shaping. `rdocx-layout` owns Word paragraph, table, header/footer and pagination geometry | Deterministic font mode (hash/golden gates) and host/CLI PDF export (`convert_1000`) |

## Behavior contracts and evidence

| Surface or placement | Exact behavior and boundary examples | Primary source identity and location | Local discriminator or pending evidence |
|---|---|---|---|
| Word line pitch, paragraph spacing, table geometry and pagination | Every repaired rule must cite the exact Word 16.115 / `convert_1000` oracle PDF geometry and include a minimal synthetic in-code regression proving the before/after positioned coordinates and page break | Microsoft Word oracle PDFs pinned in `neurotic_docx_bench` `convert_1000.csv` (SHA-256 verified) and `docs/hld/08-rendering-spec.md` | Synthetic in-code `rdocx-layout` / `rdocx` coordinate & golden tests plus full `convert_1000` clean-subset ITT measurement |

## Dependency readiness

- `Depends on`: `F-X413a` (pending, approved) and `F-X322` (pending, approved).
- Implementation waits until both `F-X413a` (`1000/1000` baseline) and `F-X322` (Word body baseline residuals) complete so layout measurements build on the reconciled baseline.

## Acceptance criteria

| ID | Input or setup | Expected observation or refusal | Consumers | Local test | Final gate or pending evidence |
|---|---|---|---|---|---|
| A1 | Clean-subset root-cause clusters from `F-X413a` `convert_1000` baseline | Every top layout, font-metric, spacing, table and pagination defect has a minimal synthetic in-code regression failing before the fix and passing after | `oxml-layout`, `rdocx-layout`, `rdocx` | Named synthetic `rdocx-layout` / `rdocx` regressions added per root-cause cluster | Full `convert_1000` clean subset re-scored |
| A2 | `convert_1000` `clean` subset (`442` docs) on release `rdocx-cli` | Clean-subset ITT mean improves from `55.97` toward `>= 82.0` (closing the gap to `#1` `docx-editor` `85.12`) with page-count mismatches cut sharply from `84` | `rdocx-cli`, `rdocx-layout`, `oxml-layout` | Stratified local `convert_1000` smoke subset during iteration | Full `convert_1000` oracle scoring at completion, temporary PDFs cleaned up |
| A3 | Deterministic hash harness (`49` entries) and golden PNGs | Zero unexplained deltas. Every intentional rendering delta is isolated, visually inspected and recorded in its own commit per `Q-S962-08` | Workspace gates | `python3 scripts/hash_harness.py --check` | `golden_png_harness.py --check` and full `/verify --full` |

## Test matrix

| Case | Modes or state combined | Expected difference or agreement | Wrong implementation rejected |
|---|---|---|---|
| C1 | Deterministic bundled font mode vs host CLI PDF mode on fixed synthetic Word documents | Layout rules improve fidelity in both deterministic and host font modes without NaN, overlap or clipping | Tuning metrics only for a macOS system font while regressing bundled Carlito/Caladea/Liberation metrics |
| C2 | Single-page vs multi-page (`3+` pages) clean documents with tables, headers/footers and lists | Page 2+ vertical alignment tracks Word oracle without cumulative drift | Fixing Page 1 top offset while leaving per-line leading drift that breaks Page 2+ pagination |

## Rejected alternatives

- **Hardcoding per-document hacks or corpus-specific special cases**: rejected. every change must be a general OOXML/Word layout rule verified by synthetic in-code regressions.

## Test plan

**Test gate**: `golden` (from `docs/hld/14-development-backlog.md`).

| Timing | Category | Test | Asserts |
|---|---|---|---|
| local scoped | golden / regression | Per-cluster synthetic layout coordinate and PDF/PNG tests in `crates/rdocx-layout` and `crates/rdocx` | Exact before/after positioned geometry and pagination matches Word behavior |
| final sprint | oracle + harness | Full `neurotic_docx_bench` `convert_1000` scoring + `hash_harness.py --check` + `golden_png_harness.py --check` | Clean subset ITT target met, all harness deltas intentional and declared, temporary outputs removed |

## HLD impact

- `docs/hld/08-rendering-spec.md` (document refined Word compatibility line metrics, font substitution, table geometry and pagination rules)
- `docs/hld/12-testing-strategy.md` (record updated `convert_1000` clean-subset fidelity evidence)

## Risk routing

- **Layout, pagination, line breaking, text shaping** (`docs/hld/08-rendering-spec.md`): mandatory deterministic font mode for baselines. never record against system fonts. declare every intentional hash-harness delta explicitly.
- **Bundled fonts** (`docs/hld/15-build-and-toolchain.md`, only if any new bundled font family is proposed): verify real licence and `oxml-layout` `.crate` archive size stays `<= 10 MiB` (currently `9,721,279` bytes, leaving `~764 KiB` headroom, so prefer metric/mapping fixes over adding TTF bytes).
- **An external oracle comparison** (`.claude/skills/differential-testing.md`): pin `neurotic_docx_bench` edition `2026-12` SHA-256 fixtures.

## Hash harness

Expected to produce intentional, reviewed deltas on Word rendering baselines if line-height, spacing or table geometry changes improve Word fidelity (`Q-S962-08`). Exclusive holder of the hash-harness baseline in its wave.

## Implementation checklist

- [ ] Run stratified gap decomposition on `F-X413a` post-fix `convert_1000` clean and diff-page documents.
- [ ] Implement highest-leverage general Word layout, font-metric, spacing, table and pagination fixes with synthetic in-code regressions.
- [ ] Review and declare any intentional hash-harness / golden-PNG deltas in dedicated labelled commits.
- [ ] Re-measure `convert_1000`, delete temporary PDFs/PNGs, update HLDs, run `/microscope F-X413c --working` (including `hygiene`) and `/verify --scoped F-X413c`.

## Open questions

| ID | Affected F-IDs and A-IDs | Decision and recommendation | Status and answer/source |
|---|---|---|---|
| Q-S962-08 | `F-X413c` A3, `F-X413d` A3 | Authorize deliberate, visually verified re-recording of affected Word hash-harness and golden-PNG baselines (in isolated labelled commits with exact delta summaries) when general Word-compatibility layout or tracked/comment rendering fixes improve `convert_1000` fidelity (Recommended, required because closing a 29-point visual fidelity gap necessarily changes rendered Word PDF bytes) vs forbidding any Word baseline movement. | Answered 2026-12-11 by user: Recommended (authorize deliberate, visually verified re-recording of affected Word baselines in isolated labelled commits). |
