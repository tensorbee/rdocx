# F-303 composed Word layout microscope pass 12

**Reviewed** four tracked files with 668 insertions and 57 deletions against `2d17676c4ecd262a4290501b4cadb168de73bd02`. The tracked binary diff SHA-256 was `3b7d92cb12eed6d5a4a4c4a038e358ee75ef80a270aeb155e9829e2a25cccfbe`.

**Verdict** 1 defect, 0 additional spec or HLD mismatches, 0 smells, and 0 nitpicks.

## Closed finding

D1 is closed. The measured projection now requires its final whole-number tick to equal the declared upper bound. The fallback still generates the explicit Word ticks independently. The regression moves only the upper bound of the qualified chart and checks existing plot geometry, no synthetic frame, and the retained explicit labels. The pre-fix RED fails at the plot assertion and both exact scoped chart tests pass after the repair. `crates/oxml-chart/src/lib.rs:4440`, `crates/oxml-chart/src/lib.rs:4729`, `crates/oxml-chart/src/lib.rs:18775`, `crates/oxml-chart/src/lib.rs:18794`, `crates/oxml-chart/src/lib.rs:18807`, `/private/tmp/rdocx-s100-f303-evidence/word-column-pass12-red.log:13`, and `/private/tmp/rdocx-s100-f303-evidence/word-column-pass12-chart-tests.log:9`

## Defect

### D2. A Word chart-space style in AlternateContent bypasses the explicit-appearance check

The new direct `c:style` and `c:clrMapOvr` controls select the established projection. Word also stores an explicit chart-space style in `mc:AlternateContent`. I inspected a genuine Word part with this wrapper immediately after `c:roundedCorners`. Its `mc:Choice Requires="c14"` contains `c14:style` and its `mc:Fallback` contains `c:style`. The parser stores the wrapper as raw at the current boundary because its root is outside ChartML. At this position the wrapper is in slot 3, where the admission check sees no qualified direct style. Splicing just that wrapper and its namespace bindings into the otherwise qualifying fixture leaves `spPr` and `txPr` absent and still allows the new white fill and gray outline. Both branches explicitly select appearance. The fixture's additional modeled paint was excluded from this source counterexample, and the wrapped-only combination has no executed regression yet. Keep the established projection for this wrapper without changing branch selection or publishing its raw bytes differently. Add a control using the observed wrapper and retain the plain-chart positive control. `crates/oxml-chart/src/lib.rs:3293`, `crates/oxml-chart/src/lib.rs:4336`, `crates/oxml-chart/src/lib.rs:13749`, `crates/oxml-chart/src/lib.rs:15809`, `crates/oxml-chart/src/lib.rs:15939`, `crates/oxml-chart/src/lib.rs:15989`, `crates/oxml-chart/src/lib.rs:18784`, and `docs/hld/08-rendering-spec.md:4037`

Native evidence is the `word/charts/chart1.xml` member of `/private/tmp/rdocx-s100.HQ2ELm/target/s100-word-reference/s100-native-body-header-charts.docx`.

## Verified scope

Word still uses its resolved chart space. PowerPoint still calls the shared renderer and cannot enter the Word-only projection. The exact chart and native suites, scoped Clippy, and WASM check passed. The exact renderer SHA-256 `02a1f831b1a39970424aac9f480d0c73faa60684f32af73ee0c1e4cff75020f6` passed the declared whole-page Word comparison in receipt `fae3dfc2112e173db9cfcd338eb3b3a12eceabc8569b37b9980a1fefed882fc7`. The exact replay also passed eight held-out nested, frame, and font chart instances. The integrated A-B1 gate remains separate. `crates/rdocx-layout/src/engine.rs:23083`, `crates/rpptx-layout/src/context.rs:1332`, `crates/oxml-chart/src/lib.rs:3247`, `/private/tmp/rdocx-s100-f303-evidence/word-column-pass12-chart-tests.log:9`, `/private/tmp/rdocx-s100-f303-evidence/word-column-pass12-rdocx.log:30`, `/private/tmp/rdocx-s100-f303-evidence/word-column-pass12-clippy.log:7`, `/private/tmp/rdocx-s100-f303-evidence/word-column-pass12-wasm.log:7`, `/private/tmp/rdocx-s100-f303-evidence/word-column-held-pass12.log:1`, and `.claude/plans/F-303-design.md:81`
