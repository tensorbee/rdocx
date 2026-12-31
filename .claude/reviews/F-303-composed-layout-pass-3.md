# F-303 composed Word layout microscope pass 3

**Reviewed** the five-file chart remediation with 283 insertions and 13 deletions from integrated base `0bd86b8b03b41c1a196970e9fa8501f9fceb834f`. The tracked binary diff SHA-256 at entry and exit was `9d9b40497fa5a0a010570153664e9237e21bdf1db88fe5f0f013075fc69e174e`.

**Verdict** 1 defect, 0 independent spec or HLD mismatches, 0 smells, and 0 nitpicks. The combined native Word layout acceptance gate remains open.

## Defects

### D1. Decimal intervals can lose an endpoint or produce a spurious zero label

`crates/oxml-chart/src/lib.rs:4154`, `crates/oxml-chart/src/lib.rs:4161`, `crates/oxml-chart/src/lib.rs:4318`, and `crates/oxml-chart/src/lib.rs:12115`

The interval count takes the floor of the rounded quotient after advancing it by one floating-point step. That adjustment cannot recover cancellation from subtracting the bounds. With a minimum of `100.2`, maximum of `100.3`, and major unit of `0.1`, the quotient is below one by many steps. The count is zero, although the renderer's own integer-indexed fused operation computes the first increment exactly equal to the stored maximum. The upper endpoint and its gridline, tick and label are skipped.

The same calculation passes the unnormalized value directly to the label formatter. For an axis with minimum `-0.3`, a positive maximum, and major unit `0.1`, the fourth lattice point is a small positive residue instead of zero. General formatting prints the residue and a custom zero section cannot select it. I independently reproduced both arithmetic cases with the same fused operation and next-representable quotient. Add controls for a decimal upper endpoint, a nearby off-lattice endpoint, and an interior zero while preserving the bounded iteration and single coordinate used for all axis annotations.

## Other paths examined

- A qualified interval is resolved against the effective axis and local element namespace declarations. The existing shared attribute reader handles XML attribute decoding. The code retains the raw nodes, falls back for duplicate, nonpositive, nonfinite, malformed and over-cap intervals, and limits the new path to Word's single Cartesian chart renderer with two explicit linear bounds. The marks still use their existing domain and clipping. `crates/oxml-chart/src/lib.rs:3238`, `crates/oxml-chart/src/lib.rs:4111`, `crates/oxml-chart/src/lib.rs:4284`, and `crates/rdocx-layout/src/engine.rs:23074`
- The captured RED regression shows the previous automatic lattice for an explicit native Word chart. The GREEN log records twelve native chart checks, including chart and workbook byte preservation. The shared-renderer test verifies common gridline and tick coordinates, unchanged plot marks, and unchanged automatic Word and PowerPoint output. Scoped strict Clippy completed. I inspected the retained direct Word and candidate PDF text and both contain the expected labels for the observed off-grid chart. That original positive covers the intended path and uses exactly representable operands, so it does not rule out D1. `crates/rdocx/tests/regression_test.rs:444873`, `crates/oxml-chart/src/lib.rs:18222`, `docs/hld/08-rendering-spec.md:4024`, and `docs/hld/12-testing-strategy.md:6362`
- The worktree shows the expected tracked changes and no unrelated untracked files. The rendered fixture, paired native export, and scoped logs serve the active comparison.

## Final acceptance

The direct Word labels support this focused chart effect. The combined native Word comparison for the whole page and chart and SmartArt composition remains open. This pass does not qualify A2 or final integrated A-B1. Internal measurements are omitted. `.claude/plans/F-303-design.md:79`
