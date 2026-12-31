# F-X438, Qualify direct RGB page rendering for native previews

**Status**: completed
**Sprint**: S100
**Size**: M
**Depends on**: none

## Problem

[PR #462](https://github.com/tensorbee/rdocx/pull/462) at
`b4945d7df8361e9aa155a05aeb6f3608e0a3a2e6` adds a container-free raster
path. The pinned PR body SHA-256 is
`90d3193d6d9d81f3c35ab7d5cea8582bf804d20ee2aa733d2a15d443277aaca8`. The released base already has `RgbPage`, the public entry point and
line-level PNG controls in `crates/oxml-pdf/src/{lib,raster}.rs`. The PR
reports two unqualified Poppler checks and an Android measurement with
layout already cached. The released RGB tests already cover the wider pixel and bounds
matrix. Qualification owes the integrated rerun and reproducible
time and allocation observations.

## Spec reference

- `docs/hld/14-development-backlog.md`, F-X438 native preview test gate.
- `docs/hld/08-rendering-spec.md`, page raster output and deterministic fonts.
- `docs/hld/12-testing-strategy.md`, Poppler-based PDF fidelity.

## Approach

Qualify the existing API rather than importing the earlier patch. Its public
signature is `render_page_to_rgb(&LayoutResult, usize, f64) -> Option<RgbPage>`
with a zero-based page index and DPI. `RgbPage` carries `u32` width and height
and a `Vec<u8>` of packed RGB888. Rows run top to bottom and stride is
`width * 3`. The output composites to white and uses the shared raster
geometry. Return `None` for bad page indexes, non-positive or non-finite
DPI or page dimensions, and pixel counts over the existing
`64 * 1024 * 1024` bound. Existing PNG and raster APIs are unmodified.

## Consumer map

| Rule | Entry and caller | Output and lifecycle |
|------|------------------|----------------------|
| Raw preview bytes | `oxml_pdf::render_page_to_rgb` on the existing layout | Compare packed output to the matched PNG decode |
| Encoded control | `oxml_pdf::render_page_to_png` and independent PNG decoder | Verify dimensions, white matte and pixel identity |
| Native renderer checks | Existing PDF and raster tests through pinned `pdftoppm` | Qualify the two cases the contributor could not run |

## Behavior contracts and evidence

`crates/oxml-pdf/src/raster.rs` computes ceiling-scaled dimensions at
`dpi / 72` and keeps the shared demultiply and white flatten semantics.
Measure raw and PNG-plus-decode on the same loaded layout, page and DPI.
Report elapsed time and allocations independently under the same runnable
release build. Retain input and tool identities. Use the same two prelaid
pages as the existing RGB fixture at 72 and 150 DPI. Run five untimed
warmups and at least thirty paired observations, alternating which path
runs first. Consume the output bytes in both paths. Report per-page
median and p95 elapsed time plus allocation count and bytes per call.
Do not include test fixture construction, layout, worker startup, or
timing setup in either path. Run timing separately from allocator
instrumentation so it does not distort the observation.

## Dependency readiness

No formal dependency. Poppler 26.01.0 is pinned in `ci.yml` and required
for final qualification. A base-only diagnostic on `1f1931ff8` passed the
two existing RGB tests. With system Poppler 26.09.0, the painted rectangle
passed and the rotated-gradient test stopped at its exact version check.
This confirms that the system executable cannot qualify the pinned gate.
Built Poppler 26.01.0 with `scripts/install_pinned_poppler.py`. Both the
painted rectangle and rotated-gradient tests passed using that executable
on the same S100 base. The build receipt and binary are local under
`target/s100-poppler-26.01.0`. Repeat the applicable evidence at the final
integrated source.

## Acceptance criteria

| ID | Setup | Expected | Evidence |
|----|-------|----------|----------|
| A1 | Text, image and partially transparent drawing at 72 and 150 DPI | Decoded PNG and raw RGB agree pixel for pixel, including edges | Existing `rgb_entry_matches_png_decoded_rgb` |
| A2 | Empty, invalid and over-budget request | Return `None` and preserve the PNG contract | Existing `rgb_entry_handles_white_background_invalid_pages_and_bounds` |
| A3 | Independent painted rectangle and rotated gradient | Both previously unqualified tests pass with pinned Poppler | Final integrated gate |
| A4 | Warmed repeated prelaid page at matched DPI | Report time and allocations for both paths | Reproducible local measurement, contributor Android result remains separate |

## Test matrix

Compare an empty background, text with antialiased edges and a translucent
image or drawing. Include a second page with distinguishable dimensions.
Check the first out-of-range page, NaN, zero and a count above the cap.
Distinguish a direct premultiplied copy from the reference white matte.

## Test plan

Run scoped `oxml-pdf` RGB cases. The backlog test gate requires both
`fx195_combined_pdf_synthesis_matches_independent_painted_rectangle` and
`rotated_linear_gradient_renders_with_its_axis_rotated` with Poppler
26.01.0. Retain separate timing and allocation observations as described
in A4. Final acceptance uses the unfiltered integrated verification.

## HLD impact

- `docs/hld/08-rendering-spec.md`
- `docs/hld/12-testing-strategy.md`

## Risk routing

Contributed PR, public Rust API and performance measurement. Pin patch and
released source, cover the public raster consumer with scoped tests,
dry-run packaging in the integrated gate, and identify the measurement
workload, build and warmup explicitly.

## Hash harness

Unchanged. The established encoded raster path is the comparator.

## Implementation checklist

- [x] Map the released implementation and existing controls against the pinned PR.
- [x] Run the base RGB and pinned Poppler cases.
- [x] Produce the paired timing and allocation observations on the prelaid pages. Retain them privately.
- [x] Check for uncovered regressions. The existing controls cover the qualification matrix.
- [x] Run both pinned Poppler cases, the WASM build and the deterministic hash harness at the final integrated gate.

## Open questions

None. The exact Android workload is external and the contributor's
reported speedup remains an observation.
