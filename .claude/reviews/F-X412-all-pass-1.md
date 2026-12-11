# Microscope review: F-X412 (all lenses, pass 1)

**Feature**: F-X412 (Support EMF clipping paths and regions in the oxml-pdf EMF player)
**Branch**: `work/f-x412-gemini`
**Reviewer**: gemini
**Scope**: Working diff across `crates/oxml-pdf/src/image.rs` and `docs/hld/08-rendering-spec.md`

## Summary

0 defects, 0 smells, 0 nitpicks.

## Findings by lens

### Correctness

0 findings. `EmfState::clip` carries the active raster mask across `SAVEDC` and `RESTOREDC`, handles all five `RGN_*` modes (`RGN_AND`, `RGN_OR`, `RGN_XOR`, `RGN_DIFF`, `RGN_COPY`), supports `EMR_SELECTCLIPPATH` (67), `EMR_EXTSELECTCLIPRGN` (75), `EMR_INTERSECTCLIPRECT` (30) and `EMR_EXCLUDECLIPRECT` (29), and masks fills, strokes and `STRETCHDIBITS` while keeping unclipped pixel writes byte-identical.

### OOXML and schema discipline

0 findings. No XML schema surface changed. `docs/hld/08-rendering-spec.md` reflects the current EMF player capabilities accurately.

### Structure and boundaries

0 findings. No new crate, module, trait, feature flag or public API surface was added. `oxml-pdf` remains free of `rdocx-*` or `rpptx-*` dependencies.

### Security and robustness

0 findings. `EMR_EXTSELECTCLIPRGN` checks `dwSize == 32`, `iType == RDH_RECTANGLES`, `rect_count <= MAX_EMF_CLIP_RECTS` (`65_536`) and `32 + rect_count * 16 <= rgn_data.len()` before iterating, preventing OOM or panic on malformed counts. `SAVEDC` is capped at `MAX_EMF_SAVEDC_DEPTH` (`64`).

### Tests and evidence

0 findings. Both new unit tests (`emf_clipping_limits_fills_and_bitmaps_until_reset_or_restore` and `emf_clipping_rejects_malformed_region_counts_and_bounds_savedc`) and all `image::tests` pass. `cargo clippy -p oxml-pdf --all-targets --all-features -- -D warnings`, `cargo fmt --all --check` and `scripts/prose_check.py` pass cleanly.

### Hygiene (disk and ad-hoc files)

0 findings. Worktree `/Users/atulsharma/Documents/projects/tensorbee/rdocx-s962-f-x412-gemini` uses shared `CARGO_TARGET_DIR` with no local `target/` directory, zero untracked scratch files and zero temporary raster outputs.
