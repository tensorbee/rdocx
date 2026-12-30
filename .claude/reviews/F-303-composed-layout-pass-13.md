# F-303 composed Word layout microscope pass 13

**Reviewed** four tracked files with 810 insertions and 57 deletions against `2d17676c4ecd262a4290501b4cadb168de73bd02`. The tracked binary diff SHA-256 at entry and exit was `6e5636d182a9db0e1fd9b8b15a9963eeaf31c7a9673102c87807a3f7f47c9d53`.

**Verdict** 0 defects, 0 spec or HLD mismatches, 0 smells, and 0 nitpicks.

## Closed findings

D2 is closed. The qualifier visits every retained ChartSpace child regardless of schema boundary. It admits only trivia, one qualified false `roundedCorners`, and one qualified `externalData` with a relationship ID and a single qualified false `autoUpdate`. It separately checks ChartSpace attributes and retained Chart attributes and children. Direct styles, color maps, Word's chart-space style wrapper, and other opaque ChartSpace and Chart controls therefore use the established projection. The scan checks expanded names and validates the parent-local relationship and child namespaces. `crates/oxml-drawing/src/order.rs:35`, `crates/oxml-chart/src/lib.rs:4336`, `crates/oxml-chart/src/lib.rs:4394`, `crates/oxml-chart/src/lib.rs:4405`, and `docs/hld/08-rendering-spec.md:4032`

The test transplants the Word Choice and Fallback style structure recorded in Pass 12 into the qualifying chart between `roundedCorners` and `chart`. The pre-fix RED reaches the rendering comparison with the extra filled frame. Exact GREEN requires equality with the established rendering, checks the previous plot bounds, and checks that writing retains the wrapper bytes. Ordinary workbook metadata and trivia keep the positive render. Other negative controls cover duplicate rounding, an active auto-update flag, an opaque workbook child, a trailing ChartSpace child, a raw Chart control, direct style, and a color map. `crates/oxml-chart/src/lib.rs:18875`, `crates/oxml-chart/src/lib.rs:18909`, `/private/tmp/rdocx-s100-f303-evidence/word-column-pass13-red.log:13`, and `/private/tmp/rdocx-s100-f303-evidence/word-column-pass13-chart-tests.log:9`

D1 remains closed. The upper endpoint must be a whole-number tick for measured geometry. The separate Word annotation fallback retains the explicit interval for the upper-off-grid control. `crates/oxml-chart/src/lib.rs:4540`, `crates/oxml-chart/src/lib.rs:4829`, and `crates/oxml-chart/src/lib.rs:18946`

## Verification

The Word layout still supplies its owner-resolved chart space. PowerPoint still takes the shared chart entry point, and the exact chart tests include the shared geometry comparison. The exact scoped Word regression suite, Clippy, and WASM target check passed. `crates/rdocx-layout/src/engine.rs:23083`, `crates/rpptx-layout/src/context.rs:1332`, `crates/oxml-chart/src/lib.rs:3247`, `crates/oxml-chart/src/lib.rs:18859`, `/private/tmp/rdocx-s100-f303-evidence/word-column-pass13-rdocx.log:30`, `/private/tmp/rdocx-s100-f303-evidence/word-column-pass13-clippy.log:7`, and `/private/tmp/rdocx-s100-f303-evidence/word-column-pass13-wasm.log:7`

The exact renderer SHA-256 `a320eacaf22f7498fa64cfe9ec580c361fd4d912422939ed4feec1e9c02d7688` passed the declared whole-page Word comparison in receipt `fae3dfc2112e173db9cfcd338eb3b3a12eceabc8569b37b9980a1fefed882fc7`. Its replay also passed all eight held-out nested, frame, and font chart controls. The integrated A-B1 gate remains separate. `/private/tmp/rdocx-s100-f303-evidence/word-column-composed-pass13.log:1`, `/private/tmp/rdocx-s100-f303-evidence/word-column-held-pass13.log:1`, and `.claude/plans/F-303-design.md:81`
