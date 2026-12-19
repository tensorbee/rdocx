# F-X269, all aspects, pass 2

**Reviewed**: Claim Base 460e27cb809676ddc87349291a49b63ed0901c42 and canonical design 319a6287f6fffbbba6337510349dedfa862d9d47. Reviewed work/f-x269-codex source and scoped receipts independently of the implementing worker. The exact 11-file working diff has 1512 additions and 37 removals. Diff SHA-256 `7eef2b353df290b364578e53c566a1da12e1d1378333bccd373469dbbf278017`.

**Verdict**: 0 defects, 0 smells, 0 nitpicks.

## Defects

None.

## Smells

None.

## Nitpicks

None.

## Checks

- Correctness. `crates/rpptx-layout/src/context.rs:1632` limits the Gaussian path to the supported rectangle, fill, effect and placement. `crates/oxml-layout/src/output.rs:465` supplies the same finite foreground-and-shadow union to expanded wipes and the animation pivot. `crates/rpptx-layout/src/context.rs:3727` computes the center shift and commits offset, radius and translation together only for direct, originally axis-aligned and fixed-offset owners in the approved scope. The existing geometry and motion state reaches original callers.
- Contract. `crates/rpptx-layout/src/timeline.rs:122` expands the axis-aligned mask and independently retires the matching completed entrance clip. Distinct public caller clips and rotated active-wipe fallback are covered by asserted paint. `crates/rpptx-layout/src/context.rs:3630` refuses ambiguous direct target identities. The same owner must hold the completed wipe and remain the current visual owner at `crates/rpptx-layout/src/timeline.rs:928`. The standalone timing route, group targets, remove/freeze, later explicit hide, scope boundaries and competing WithEffect behavior have discriminating controls.
- Composition. `crates/oxml-pdf/src/raster.rs:679` clips the Gaussian scene at one compositing boundary. The legacy layer retains its masks and shadow algorithm. `crates/rdocx/src/svg.rs:671` emits the analytic shadow under the same group clip and wipe as its foreground. The SVG interpreter tests compare actual channels under wide, tight, fractional, parent and same-group clipping and a rotated static control.
- Panics and resources. `crates/oxml-pdf/src/raster.rs:933` rejects unrepresentable support and clamps its output rectangle before bounded pixel iteration. `crates/rdocx/src/svg.rs:714` validates the transform and physical support before constructing two bounded axis profiles. The same-source observer retained foreground for a 1,000,000 pt radius, unrepresentable support, nonfinite radius and nonfinite offset. SVG diagnostics distinguish invalid values from a finite page-bounded result.
- OOXML. The new route consumes the existing authored DrawingML values and writes no package parts or timing XML. In-memory package controls exercise the ordinary facade and deterministic rendering. The PDF effect-color match extends existing validation and preserves the unsupported group-effect boundary.
- Tests. The three original REDs cover the Gaussian falloff, the expanded wipe and retained entrance. The later REDs cover same-group and fractional clips, rotated terminal clipping and pivot placement. Fixed-source controls assert public paint, rendered SVG and positioned motion, alongside retained timeline, neutral shadow and lowerer regressions. The public source-bound native diagnostic used unchanged regenerated inputs. All ten primary timing samples and 17 additional direction/offset controls meet 1 pt and 0.99 SSIM at the deciding cutoff 240. Static foreground boxes agree exactly and measured shadow edges are within 0.48 pt at the retained cutoffs. Cutoff 250 sensitivity remains recorded. The sources, product and native hashes and diagnostic receipts are linked through `.claude/scratch/S98-F-X269-source-bound.zip`, SHA-256 `6c06159b8ce19459537eb33c29155e527d7d86e01c275b79cc6d86f8b1a0dc4a`. The original native source identities and final integrated acceptance remain pending.
- Structure and hygiene. The affected effect is a variant of the existing non-exhaustive enum. The bounds and CDF policy are shared by their existing consumers. The feature adds no crate, module, dependency or fixture file. In-memory tests use existing carriers. The exact native inputs, retained diagnostic images and focused logs live outside tracked source. No final hash, pixel, native provenance, publication, binding or WASM acceptance verdict is inferred from this review.
