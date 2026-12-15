# F-X418, Close remaining chart, frame, TOC render and Word thumbnail grid gaps

**Status**: completed
**Sprint**: S96.2
**Size**: L
**Depends on**: none

## Problem

Four concrete visual and capability gaps remain from `hadim/rdocx-skills/benchmark`:
1. **Visual finding F9 (still reproducing)**: `pptxgenjs` bar and line charts emit a third `<c:axId>` for an undeclared series axis, causing `oxml-chart` / `rpptx` to fail with `expected 2, found 3` and draw `"Unsupported chart"` placeholders (11 of 16 charts in `pptx-M`).
2. **Combo bar+line charts**: `oxml-chart` rejects `<c:plotArea>` containing two plot families (such as `<c:barChart>` + `<c:lineChart>`), drawing placeholders on real decks like the UKCES 69-slide pack (`0.63` SSIM / `0.42` ink F1 vs LibreOffice `0.84` / `0.99`).
3. **Word TOC render and `w:framePr` positioning**: during PDF/PNG rendering, `rdocx` rewrites a cached TOC's page numbers and underlines TOC entries differently from Word's cached display, and `w:framePr` framed paragraphs (such as `yAlign="bottom"`) land at incorrect positions.
4. **Word thumbnail contact-sheet grid (`➖`)**: `rdocx` has no thumbnail grid command or helper for Word documents (the last `➖` row in the visual capabilities table).

## Spec reference

- `docs/hld/09-charts-spec.md`, "Plot families, combo charts and axis tolerances".
- `docs/hld/08-rendering-spec.md`, "Framed paragraphs, cached TOC fields and raster contact sheets".
- `docs/hld/10-bindings-spec.md`, "CLI and Python thumbnail grid surfaces".

## Approach

1. **`pptxgenjs` 3rd undeclared `c:axId` tolerance (`crates/oxml-chart/src/lib.rs`)**:
   - When parsing `<c:barChart>` or `<c:lineChart>`, if 3 `<c:axId>` children are present and exactly 2 match declared axes in `<c:plotArea>` while the 3rd is an undeclared trailing series-axis ID (the `pptxgenjs` pattern), preserve the raw 3rd ID for round-trip fidelity and bind the plot to the 2 declared axes for rendering instead of rejecting the chart. Keep strict validation (`rpptx validate` under `F-X417`) able to flag invalid undeclared primary/secondary axis references cleanly.
2. **Combo bar+line chart rendering (`crates/oxml-chart/src/lib.rs`)**:
   - Allow typed rendering of combo `<c:plotArea>` containing `<c:barChart>` plus `<c:lineChart>` sharing primary axes (or using a secondary value axis on the right), drawing bars first and lines on top while preserving all raw XML on round-trip.
3. **Word cached TOC render fidelity and `w:framePr` positioning (`crates/rdocx-layout/src/`)**:
   - Preserve Word's cached TOC field result text and direct/style run formatting during layout and PDF/PNG render unless an explicit field update was requested (do not overwrite cached page numbers or synthesize hyperlink underlines where the TOC style suppresses them).
   - Honor `w:framePr` vertical/horizontal anchor alignment (`yAlign="bottom"`, `yAlign="top"`, `yAlign="center"`, `xAlign`, `vAnchor`, `hAnchor`, explicit `x`/`y`/`w`/`h`) when positioning framed paragraphs in `rdocx-layout`.
4. **Word contact-sheet thumbnail grid (`crates/rdocx/src/`, `crates/rdocx-cli/src/`, `crates/rdocx-py/src/`)**:
   - Add `rdocx thumbnail` (or `rdocx render --grid <cols>x<rows>`) plus a native/Python `render_thumbnail_grid` helper that tiles rendered page thumbnails with page-number labels into PNG sheet(s) in deterministic font mode.

## Consumer map

| Rule | Entry points and outputs | Shared provider and caller policy | Lifecycle stages compared |
|---|---|---|---|
| `pptxgenjs` 3rd `axId` and combo bar+line charts | `oxml-chart` render/parse, `rpptx` PDF/PNG, `rdocx` PDF/PNG | Single shared `oxml-chart` engine | Render and XML round-trip |
| Cached TOC render and `w:framePr` | `rdocx-layout`, `rdocx-pdf`, `rdocx render` | Shared `rdocx-layout` paginator | PDF and PNG parity |
| Word contact-sheet grid | `rdocx` native, `rdocx-cli thumbnail`, `rdocx-py` | Shared raster compositor over `rdocx` page renderer | CLI and Python |

## Behavior contracts and evidence

| Surface or placement | Exact behavior and boundary examples | Primary source identity and location | Local discriminator or pending evidence |
|---|---|---|---|
| `pptxgenjs` bar/line chart | 3 `<c:axId>` with 2 declared axes renders bars/lines cleanly with zero `"Unsupported chart"` diagnostics | `crates/oxml-chart/src/lib.rs` | Synthetic `pptxgenjs`-shape chart render test |
| Combo bar+line chart | `<c:barChart>` + `<c:lineChart>` renders both series geometries (and optional secondary axis) without placeholder | `crates/oxml-chart/src/lib.rs` | Combo chart PDF/SVG/PNG test |
| Cached TOC and `w:framePr` | Cached TOC text/underline styling preserved on render, `w:framePr yAlign="bottom"` placed at page/margin bottom | `crates/rdocx-layout/src/` | Synthetic layout coordinate and PDF text/style tests |
| Word thumbnail grid | Produces labelled grid PNG(s) for multi-page DOCX | `crates/rdocx-cli`, `crates/rdocx-py` | CLI and native PNG dimension/pixel test |

## Dependency readiness

- Independent of other S96.2 stories. Coordinates cleanly with `F-X417` (strict validator flags undeclared primary/value `axId` when a declared axis is missing, while rendering tolerates `pptxgenjs`'s extra 3rd trailing series `axId`).

## Acceptance criteria

| ID | Input or setup | Expected observation or refusal | Consumers | Local test | Final gate or pending evidence |
|---|---|---|---|---|---|
| A1 | `pptxgenjs`-style `<c:barChart>` and `<c:lineChart>` with 3 `<c:axId>` and 2 declared axes | Renders actual chart geometry with zero `"Unsupported chart"` placeholder diagnostics and preserves XML on save | `oxml-chart`, `rpptx`, `rdocx` | `fx418_pptxgenjs_third_axid_renders_without_placeholder` | Included in `/verify --full` |
| A2 | Combo `<c:barChart>` + `<c:lineChart>` chart (single or dual value axis) | Renders both bar rectangles and line polylines with legend and axes, zero `"Unsupported chart"` placeholder | `oxml-chart`, `rpptx`, `rdocx` | `fx418_combo_bar_line_chart_renders_both_series` | Included in `/verify --full` |
| A3 | DOCX with cached TOC entries (non-underlined Hyperlink/TOC style) and `<w:framePr w:yAlign="bottom" w:vAnchor="margin"/>` | Rendered PDF keeps cached TOC page numbers without forced underlines and places bottom-aligned frame near margin bottom | `rdocx-layout`, `rdocx-pdf` | `fx418_cached_toc_and_frame_pr_layout_fidelity` | Included in `/verify --full` |
| A4 | Multi-page DOCX passed to `rdocx thumbnail` / `render_thumbnail_grid` | Generates valid PNG contact-sheet grid with expected tile layout and non-blank ink | `rdocx`, `rdocx-cli`, `rdocx-py` | `fx418_word_thumbnail_grid_generates_contact_sheet` | Included in `/verify --full` |

## Test matrix

| Case | Modes or state combined | Expected difference or agreement | Wrong implementation rejected |
|---|---|---|---|
| C1 | `pptxgenjs` 3 `axId` (2 valid + 1 trailing undeclared) vs 2 `axId` with 1 missing declared axis | First renders cleanly, second still fails/flags missing axis | Blindly ignoring all missing axis IDs |
| C2 | Combo bar+line with shared axis vs secondary right axis | Both render bar and line series with distinct Y scales when 2 value axes exist | Drawing only the first plot and dropping the second |
| C3 | Existing 49 hash harness fixtures | Unchanged unless any fixture uses `w:framePr` or cached TOC (record deliberate delta only if triggered) | Unintended regression on standard documents |

## Rejected alternatives

- **Downloading the full GOV.UK corpus into CI**: rejected per disk discipline and user preference to keep verification self-contained and let `hadim` run the external corpus.

## Test plan

**Test gate**: `regression` (in existing `oxml-chart`, `rdocx-layout`, `rpptx` and `rdocx-cli` test entrypoints).

| Timing | Category | Test | Asserts |
|---|---|---|---|
| local scoped | regression | `fx418_*` across `oxml-chart`, `rdocx-layout`, `rpptx`, `rdocx-cli` | F9 chart fix, combo bar+line, `w:framePr`, cached TOC, Word thumbnail grid |
| local scoped | gate | `hash_harness.py --check`, `clippy -D warnings`, `wasm32` | Deterministic output and zero warnings |

## HLD impact

- `docs/hld/09-charts-spec.md` (combo bar+line chart rendering and `pptxgenjs` trailing series `axId` handling)
- `docs/hld/08-rendering-spec.md` (`w:framePr` placement and cached TOC render policy)
- `docs/hld/10-bindings-spec.md` (Word thumbnail grid CLI and Python surface)

## Risk routing

- **Rendering change**: verify `hash_harness.py --check` (`49/49`) and `golden_png_harness.py --check`. Keep unclipped/non-frame/non-TOC baselines byte-identical.

## Hash harness

Expected unchanged (`49/49`) unless a fixture contains `w:framePr` or cached TOC entries, in which case any delta will be inspected and explicitly justified.

## Implementation checklist

- [x] Handle `pptxgenjs` 3rd trailing undeclared `c:axId` in `oxml-chart`.
- [x] Add combo bar+line chart rendering in `oxml-chart`.
- [x] Fix cached TOC render preservation and `w:framePr` positioning in `rdocx-layout`.
- [x] Add Word thumbnail contact-sheet grid in `rdocx`, `rdocx-cli` and `rdocx-py`.
- [x] Add `fx418_*` tests and update HLD08, HLD09 and HLD10.
- [x] Run `/microscope F-X418 --working` (including `hygiene`) to `0/0/0` and `/verify --scoped F-X418`.

## Open questions

None.
