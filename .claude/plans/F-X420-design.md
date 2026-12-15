# F-X420, Early-stop prefix pagination for bounded page-range Word rendering

**Status**: completed
**Sprint**: S96.2
**Size**: M
**Depends on**: none

## Problem

`hadim/rdocx-skills/benchmark` shows `rdocx render --pages 1` on a 198-page Word report (`docx-L`) takes `6.22 s` versus LibreOffice's `3.95 s`, because `rdocx` lays out all 198 pages before rasterizing page 1. When an agent asks for `--pages 1` or `--pages 1-3` during visual QA, laying out pages 4 through 198 is pure wasted work whenever no forward-dependent field requires the total document page count.

## Spec reference

- `docs/hld/08-rendering-spec.md`, "Word pagination and bounded page-range rendering".
- `docs/hld/10-bindings-spec.md`, "CLI and Python page-range render options".

## Approach

1. **Forward-dependency precheck (`crates/rdocx-layout/src/`, `crates/rdocx/src/`)**:
   - Inspect whether any rendered story (body, headers, footers, footnotes, endnotes) contains an active field whose evaluation depends on later pages (`NUMPAGES`, `SECTIONPAGES` when section extends past target, `PAGEREF` to a later bookmark, or `TOC` needing page numbers) or endnotes placed at end of document that would affect the requested prefix.
   - If no such forward dependency applies to the requested page prefix `1..=max_page`, pass `max_pages: Some(max_page)` into the `rdocx-layout` paginator.
2. **Early-stop pagination (`crates/rdocx-layout/src/engine.rs`)**:
   - Once the paginator finishes page `max_page` (committing its footer/footnotes and advancing to page `max_page + 1`), stop laying out remaining body blocks immediately and return the exact prefix of `max_page` pages.
   - Guarantee byte-identical page layout and PNG pixels for pages `1..=max_page` compared to full-document layout.
   - Fall back automatically to full pagination when forward-dependent fields exist (or when `--pages` includes a page past the early-stop window, or when full layout is requested).
3. **Wire through CLI and Python (`crates/rdocx-cli/src/`, `crates/rdocx-py/src/`)**:
   - `rdocx render --pages <spec>` and `Document::render_pages` / Python `render_pages` compute `max_page` from the requested page list and invoke the bounded prefix paginator when eligible.

## Consumer map

| Rule | Entry points and outputs | Shared provider and caller policy | Lifecycle stages compared |
|---|---|---|---|
| Bounded prefix pagination | `rdocx-layout`, `Document::render_pages`, `rdocx render --pages`, `rdocx-py` `render_pages` | Single `max_pages` limit in `rdocx-layout` with conservative forward-field check | Exact pixel parity vs full-document render |

## Behavior contracts and evidence

| Surface or placement | Exact behavior and boundary examples | Primary source identity and location | Local discriminator or pending evidence |
|---|---|---|---|
| Prefix parity | Pages `1..=k` rendered with early-stop match pages `1..=k` from full layout byte-for-byte | `crates/rdocx-layout/src/engine.rs` | Parity test comparing full vs prefix RGBA bytes |
| Forward-field safety | Document with `NUMPAGES` in page-1 footer falls back to full layout so page 1 shows `"Page 1 of 200"` accurately | `crates/rdocx-layout/src/engine.rs` | `NUMPAGES` fallback test |
| Speedup | 200-page synthetic DOCX `--pages 1` renders `>= 6x` faster than full layout (`< 0.80 s` in release) | `crates/rdocx-cli` | Release timing comparison |

## Dependency readiness

- Independent of other S96.2 stories.

## Acceptance criteria

| ID | Input or setup | Expected observation or refusal | Consumers | Local test | Final gate or pending evidence |
|---|---|---|---|---|---|
| A1 | 200-page DOCX without forward-dependent fields, `--pages 1` and `--pages 1-3` | Byte-identical PNG output vs full-document render, and release wall time `>= 6x` faster than full render (`< 0.80 s`) | `rdocx-layout`, `rdocx`, `rdocx-cli`, `rdocx-py` | `fx420_prefix_pagination_matches_full_render_and_stops_early` | Included in `/verify --full` |
| A2 | Multi-page DOCX with `NUMPAGES` field in header/footer, `--pages 1` | Automatically falls back to full layout so `"of N"` shows the exact total page count | `rdocx-layout`, `rdocx`, `rdocx-cli` | `fx420_prefix_pagination_falls_back_on_numpages_and_pageref` | Included in `/verify --full` |
| A3 | Requesting an out-of-range page (e.g. `--pages 500` on a 10-page doc) | Preserves existing out-of-range refusal/behavior without panic | `rdocx`, `rdocx-cli`, `rdocx-py` | Same test suite | Included in `/verify --full` |

## Test matrix

| Case | Modes or state combined | Expected difference or agreement | Wrong implementation rejected |
|---|---|---|---|
| C1 | Plain 200p doc, `--pages 1` vs full render page 1 | Identical layout and pixels, `>= 6x` faster | Laying out all 200 pages or subtly shifting page-1 geometry |
| C2 | Doc with `NUMPAGES` in footer, `--pages 1` | Exact total page count displayed (fallback triggered) | Showing `"Page 1 of 1"` |
| C3 | Multi-section doc with `PAGE` only (no `NUMPAGES`) | Early-stop eligible, page 1 matches full render | Unnecessarily disabling early-stop for plain `PAGE` fields |

## Rejected alternatives

- **Skipping `NUMPAGES` fallback and showing stale cached values**: rejected because it would silently corrupt footer text whenever a document was edited without Word updating cached fields.

## Test plan

**Test gate**: `regression` plus release speedup measurement.

| Timing | Category | Test | Asserts |
|---|---|---|---|
| local scoped | regression | `fx420_*` in `crates/rdocx-layout` and `crates/rdocx/tests/regression_test.rs` | Pixel/layout parity, early-stop page count, `NUMPAGES` fallback |
| local scoped | gate | `hash_harness.py --check`, `clippy -D warnings`, `wasm32` | Zero baseline drift, zero warnings |

## HLD impact

- `docs/hld/08-rendering-spec.md` (bounded prefix pagination contract and forward-field fallback rules)
- `docs/hld/12-testing-strategy.md` (200-page page-1 timing evidence)

## Risk routing

- **Layout engine change**: full layout path (`max_pages: None`) must remain untouched and byte-identical (`49/49` hashes unchanged).

## Hash harness

Expected unchanged (`49/49` hashes identical).

## Implementation checklist

- [x] Implement conservative forward-field detector and `max_pages` early-stop in `rdocx-layout`.
- [x] Wire bounded prefix pagination through `Document::render_pages`, `rdocx-cli` and `rdocx-py`.
- [x] Add `fx420_*` parity, fallback and early-stop tests and measure 200-page release speedup.
- [x] Update HLD08 and HLD12, run `/microscope F-X420 --working` (including `hygiene`) to `0/0/0` and `/verify --scoped F-X420`.

## Open questions

None.
