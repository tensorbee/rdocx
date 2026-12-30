# F-303 composed Word layout microscope pass 4

**Reviewed** the focused chart and fixture remediation, six tracked files with 342 insertions and 14 deletions against integrated base `0bd86b8b03b41c1a196970e9fa8501f9fceb834f`. The tracked binary diff SHA-256 at entry and exit was `ae5d72afc0c3e70bf5cba4c629260678adc384794f5127979d49f3ac3abff58e`.

**Verdict** 0 defects, 0 spec or HLD mismatches, 0 smells, and 0 nitpicks. The combined native Word layout gate remains open.

## Pass 3 finding

D1 is closed. The explicit Word path composes each indexed interval from the shortest decimal representations of the stored minimum and major unit when checked integer alignment is representable. The endpoint check compares each computed value directly to the maximum. This includes the decimal upper tick and excludes a nearby off-lattice upper bound. The recomposition produces an actual zero for a decimal zero crossing without flattening a genuine nonzero value into zero. Binary fused arithmetic remains available when coefficient alignment cannot be represented. Duplicate, nonfinite or over-cap in-domain ticks return to the established axis scale. Computed positions are shared by gridlines, marks and labels. `crates/oxml-chart/src/lib.rs:4154`, `crates/oxml-chart/src/lib.rs:4182`, and `crates/oxml-chart/src/lib.rs:4325`

## Verification and scope

- I independently extracted and compared the complete standalone numeric tick-label sequences from both direct Word PDFs and the paired exact candidate PDFs. The original off-grid input and the decimal input both match. The retained previous candidate missed the upper decimal endpoint and emitted a residue at the zero crossing. The exact source digest is recorded in the retained candidate replay log. `/private/tmp/rdocx-s100-f303-evidence/chart-decimal-native-green.log:1` and `/private/tmp/rdocx-s100-f303-evidence/chart-decimal-native-red.log:1`
- The reopened DOCX regression checks the complete labels for the off-grid minimum, decimal upper inclusion and nearby exclusion, exact zero, and genuine near-zero cases. Each iteration compares both the chart and workbook bytes after save. The shared control checks equal gridline and tick positions, retained plot marks, established automatic Word output and PowerPoint output, and fallback on malformed, foreign, duplicate or over-cap major units. Twelve scoped chart tests, the shared renderer case, three composition cases, and scoped Clippy passed. `crates/rdocx/tests/regression_test.rs:444873`, `crates/oxml-chart/src/lib.rs:18327`, and `docs/hld/12-testing-strategy.md:6362`
- F-X394 now binds its existing `wps` Requires token to the WordprocessingShape namespace at the Choice. The test still exercises the same edit and preservation assertions. The exact test passed. No production F-X394 code changed. `crates/rdocx/src/document.rs:33348` and `/private/tmp/rdocx-s100-f303-evidence/chart-decimal-fx394.log:10`
- Untracked worktree contents consist of the numbered reviews. The scoped outputs in the evidence directory support the current comparison and its RED and GREEN replay.

## Final acceptance

The focused native tick-label comparison passes. Whole-page layout and the combined chart and SmartArt Word acceptance remain open under A2 and final integrated A-B1. Internal measurements are omitted. `.claude/plans/F-303-design.md:79`
