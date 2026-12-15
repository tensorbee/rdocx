# F-X412, Support EMF clipping paths and regions in the oxml-pdf EMF player

**Status**: completed
**Sprint**: S96.2
**Size**: M
**Depends on**: none

## Problem

In `crates/oxml-pdf/src/image.rs:724-767`, `EmfState` has no clipping region state. EMF records `EMR_SELECTCLIPPATH` (67), `EMR_EXTSELECTCLIPRGN` (75), `EMR_INTERSECTCLIPRECT` (30) and `EMR_EXCLUDECLIPRECT` (29) fall through to the ignored arm, and fills, strokes and `STRETCHDIBITS` draw without any clipping mask. Real EMF logos that define a clipping path (`BEGINPATH`, outline, `ENDPATH`, `SELECTCLIPPATH`) before painting a larger bitmap with `STRETCHDIBITS` render as an unclipped solid rectangle in `rdocx` and `rpptx` PDF/PNG exports (PR #459, `hameddavodi`, head `a69568583e08a3a753b47d319d4e651309c2e83d`).

## Spec reference

- `docs/hld/05-drawingml-model.md`, "Vector and metafile pictures".
- `docs/hld/08-rendering-spec.md`, "The PDF backend" and "Shared picture decoding".
- `docs/hld/12-testing-strategy.md`, "The hash harness".

## Approach

No new crate, module, trait, feature flag or public API change is introduced. All edits stay inside `crates/oxml-pdf/src/image.rs`:
1. Add `clip: Option<tiny_skia::Mask>` to `EmfState` (`crates/oxml-pdf/src/image.rs:724`) with default `None`, so `SAVEDC` (`saved.push(state.clone())`) and `RESTOREDC` automatically save and restore the clipping mask alongside world transform, pen, brush and fill rule.
2. Implement clipping region combination helper supporting all five Win32 `RGN_*` modes (`RGN_AND = 1`, `RGN_OR = 2`, `RGN_XOR = 3`, `RGN_DIFF = 4`, `RGN_COPY = 5`) on raster `tiny_skia::Mask` buffers matching the target pixmap dimensions (`width x height`), rejecting unknown modes cleanly without panic:
   - `EMR_SELECTCLIPPATH` (67): rasterizes `self.closed_path` using `self.state.fill_rule`, combines into `self.state.clip`, and clears `closed_path`.
   - `EMR_INTERSECTCLIPRECT` (30) and `EMR_EXCLUDECLIPRECT` (29): maps the logical rectangle through `self.map` and combines as `RGN_AND` or `RGN_DIFF`.
   - `EMR_EXTSELECTCLIPRGN` (75): when `cbRgnData == 0` and mode is `RGN_COPY`, resets `self.state.clip = None`. otherwise parses the `RGNDATAHEADER` (`dwSize == 32`, `iType == RDH_RECTANGLES`, bounded rectangle count `<= MAX_EMF_CLIP_RECTS` such as `65_536` and checked against actual payload bytes so malformed counts never OOM or panic), maps device-unit rectangles to pixmap pixels and combines by mode.
3. Pass `self.state.clip.as_ref()` to `tiny_skia::Pixmap::fill_path` and `stroke_path`. In `STRETCHDIBITS`, sample `clip` coverage per destination pixel: skip pixels with coverage `0`, blend partially covered pixels (`1..=254`), and keep the exact unclipped pixel write when `clip` is `None` or coverage is `255` so unclipped EMF output stays byte-identical.
4. Keep `SAVEDC` stack depth bounded (`MAX_EMF_SAVEDC_DEPTH`) so malicious EMF files cannot multiply large mask clones into unbounded memory.

## Consumer map

| Rule | Entry points and outputs | Shared provider and caller policy | Lifecycle stages compared |
|---|---|---|---|
| EMF clipping masks (`SELECTCLIPPATH`, `EXTSELECTCLIPRGN`, `INTERSECTCLIPRECT`, `EXCLUDECLIPRECT`, `SAVEDC`/`RESTOREDC`) | `decode_emf_to_png` / EMF rasterization in `crates/oxml-pdf/src/image.rs`, consumed by `rdocx` PDF/PNG export and `rpptx` slide PDF/PNG export | Single `EmfPlayer` and `EmfState::clip` in `oxml-pdf` | EMF decode, Word PDF render, PowerPoint slide render |

## Behavior contracts and evidence

| Surface or placement | Exact behavior and boundary examples | Primary source identity and location | Local discriminator or pending evidence |
|---|---|---|---|
| `EMR_SELECTCLIPPATH` (67), `EMR_EXTSELECTCLIPRGN` (75), `EMR_INTERSECTCLIPRECT` (30), `EMR_EXCLUDECLIPRECT` (29) | `RGN_COPY` replaces clip (and resets to `None` on empty `EXTSELECTCLIPRGN`). `RGN_AND` intersects (when no clip is set, `RGN_AND` adopts the new mask). `RGN_DIFF` subtracts from existing clip or full-canvas mask. `RGN_OR`/`RGN_XOR` combine coverage. Malformed truncated records or oversized `nCount` never panic or over-allocate | MS-EMF sections 2.3.2.1 to 2.3.2.4, PR #459 (`hameddavodi`, head `a69568583e08a3a753b47d319d4e651309c2e83d`), `crates/oxml-pdf/src/image.rs:724` | Local RED/GREEN unit tests in `crates/oxml-pdf/src/image.rs` covering path clip on fill and bitmap, intersect/exclude rects, device region + reset, `SAVEDC`/`RESTOREDC`, malformed `nCount` refusal, and unclipped byte-identity |

## Dependency readiness

- `Depends on`: `none`.
- Ready for implementation as soon as approved.

## Acceptance criteria

| ID | Input or setup | Expected observation or refusal | Consumers | Local test | Final gate or pending evidence |
|---|---|---|---|---|---|
| A1 | Synthetic EMF defining clip path (`BEGINPATH`, polygon, `ENDPATH`, `SELECTCLIPPATH`) followed by fill and `STRETCHDIBITS` over larger rect | Pixels inside clip path are painted. pixels outside clip path remain background | `oxml-pdf`, `rdocx`, `rpptx` | `emf_clipping_limits_fills_and_bitmaps_until_reset_or_restore` | 49-entry hash harness unchanged |
| A2 | Synthetic EMF using `INTERSECTCLIPRECT`, `EXCLUDECLIPRECT`, `EXTSELECTCLIPRGN` (device rects and empty `RGN_COPY` reset), plus `SAVEDC`/`RESTOREDC` | Each clipping operation restricts pixels accurately, reset restores full canvas, and `RESTOREDC` restores prior clip | `oxml-pdf` | `emf_clipping_limits_fills_and_bitmaps_until_reset_or_restore` | Existing `oxml-pdf` EMF suite green |
| A3 | Malformed EMF with `EMR_EXTSELECTCLIPRGN` declaring `nCount = u32::MAX` or truncated header, or excessive `SAVEDC` nesting | Does not panic, does not allocate gigabytes, safely ignores/bounds invalid clip data | `oxml-pdf` | `emf_clipping_rejects_malformed_region_counts_and_bounds_savedc` | `oxml-pdf` tests green |
| A4 | Unclipped EMF fixture | Decoded pixels are byte-identical to pre-change output | `oxml-pdf` | Existing `oxml-pdf` EMF tests + hash harness | 49-entry hash harness unchanged |

## Test matrix

| Case | Modes or state combined | Expected difference or agreement | Wrong implementation rejected |
|---|---|---|---|
| C1 | Path clip + fill + `STRETCHDIBITS` vs unclipped fill + `STRETCHDIBITS` | Clipped paints only inside polygon. unclipped is byte-identical | Forgetting to pass mask to `STRETCHDIBITS` or altering unclipped pixel alpha |
| C2 | `INTERSECTCLIPRECT` + `EXCLUDECLIPRECT` + `SAVEDC`/`RESTOREDC` + empty `EXTSELECTCLIPRGN` `RGN_COPY` | Nested clip narrows, `RESTOREDC` widens back, empty `RGN_COPY` removes clip completely | Treating `EXTSELECTCLIPRGN` with `cbRgnData == 0` as no-op instead of clearing clip |
| C3 | Malformed `EXTSELECTCLIPRGN` with `nCount = 0x7FFF_FFFF` on 48-byte record | Bounded check stops cleanly with zero panic or OOM | Allocating `Vec::with_capacity(n_count)` directly from untrusted EMF bytes |

## Rejected alternatives

- **Clipping only vector fills/strokes and leaving `STRETCHDIBITS` unclipped**: rejected because the primary real-world defect in PR #459 is an EMF logo painting a gradient bitmap via `STRETCHDIBITS` through a `SELECTCLIPPATH` cross.

## Test plan

**Test gate**: `regression` (from `docs/hld/14-development-backlog.md`).

| Timing | Category | Test | Asserts |
|---|---|---|---|
| local scoped | regression | `emf_clipping_limits_fills_and_bitmaps_until_reset_or_restore` (`crates/oxml-pdf/src/image.rs`) | Old-source RED (paints outside clip), fixed-source GREEN across path clip, bitmap clip, rect clip, region clip, reset and restore |
| local scoped | regression | `emf_clipping_rejects_malformed_region_counts_and_bounds_savedc` (`crates/oxml-pdf/src/image.rs`) | Bounded allocation and zero panic on adversarial `RGNDATAHEADER` and deep `SAVEDC` |
| final sprint | harness | `python3 scripts/hash_harness.py --check` | All 49 entries unchanged |

## HLD impact

- `docs/hld/08-rendering-spec.md` (note EMF clipping mask support across fills, strokes and `STRETCHDIBITS` with bounded region/stack guards)

## Risk routing

- **Layout, pagination, line breaking, text shaping** (`docs/hld/08-rendering-spec.md`): verify deterministic font mode and 49-entry hash harness unchanged.
- **Contributed PR or new issue acceptance** (`.claude/commands/design.md`): pins PR #459 (`hameddavodi`, head `a69568583e08a3a753b47d319d4e651309c2e83d`) and adds explicit malformed `nCount` / `SAVEDC` allocation-bound tests.

## Hash harness

Expected to be unchanged across all 49 entries.

## Implementation checklist

- [x] Add `clip: Option<tiny_skia::Mask>` to `EmfState` and bounded `SAVEDC` stack check in `crates/oxml-pdf/src/image.rs`.
- [x] Implement mask combination (`RGN_AND`, `RGN_OR`, `RGN_XOR`, `RGN_DIFF`, `RGN_COPY`) and handlers for `EMR_SELECTCLIPPATH`, `EMR_EXTSELECTCLIPRGN`, `EMR_INTERSECTCLIPRECT` and `EMR_EXCLUDECLIPRECT` with strict payload bounds checking.
- [x] Apply `self.state.clip.as_ref()` to fills, strokes and `STRETCHDIBITS` while keeping unclipped writes byte-identical.
- [x] Add RED/GREEN and malformed-input tests to `crates/oxml-pdf/src/image.rs`.
- [x] Update `docs/hld/08-rendering-spec.md`.
- [x] Run `/microscope F-X412 --working` (including `hygiene`) and `/verify --scoped F-X412`.

## Open questions

| ID | Affected F-IDs and A-IDs | Decision and recommendation | Status and answer/source |
|---|---|---|---|
| none | - | No blocking product choices remain. Scope matches PR #459 plus bounded allocation checks on malformed EMF clipping records. | Closed |
