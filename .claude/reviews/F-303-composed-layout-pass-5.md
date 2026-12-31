# F-303 composed Word layout microscope pass 5

**Reviewed** the focused inline SmartArt remediation, 13 tracked files with 372 insertions and 28 deletions against integrated base `691cf414199473ffd750a1e71958cec770b9a82e`. The input digest `b98e94b528880e6a6cd93fea594c236e466ffddb13c6d483662070d47d4b3eb6` was superseded by an equivalent test-only match guard. The final tracked binary diff SHA-256 before and after the written review was `ad5fc0211949d960d4672fd16a0c9a03e52272a4d506dd76b7c8e27685de8be4`.

**Verdict** 1 defect, 0 independent spec or HLD mismatches, 0 smells, and 0 nitpicks. The combined native Word layout acceptance remains open.

## Defects

### D1. Equivalent local relationship namespaces can disable qualified SmartArt spacing

`crates/rdocx-oxml/src/drawing.rs:1678`, `crates/rdocx-oxml/src/drawing.rs:6461`, `crates/rdocx-oxml/src/drawing.rs:5705`, and `crates/rdocx-layout/src/engine.rs:23573`

The new `lo` reader compares the namespace resolver's raw byte spelling to the Relationships URI. An in-scope XML character reference is part of the spelling, so a valid URI can fail that byte comparison. Capture closes missing outer bindings and preserves local declarations. I changed the actual qualified footer fixture in memory to put only `lo` under a local alias ending in `/relationshi&#x70;s`. An independent XML parser confirmed the exact same expanded role and value. The ordinary `r:dm` still admits the data and cached drawing. The new selector nevertheless gets no layout relationship through the raw URI comparison, so the qualified canvas and following text use the ordinary advance. This is established by the package-level XML control and the affected parser and layout calls. No separate product render was recorded for the modified fixture in this review.

Decode the effective namespace before qualified role comparison, preserving raw XML. Add a control that changes only the spelling of the local layout role namespace and checks paint position and following text. Preserve the rejection of foreign and genuinely ambiguous layout selectors.

## Other paths examined

- The layout relationship is read from a direct qualified relationship element in the selected inline graphic. The package uses the physical owner's relationship graph and the selected relationship ID, checks a unique internal relationship with the expected part type, and reuses the Basic Block List qualifier. Existing SmartArt data and cache selection remains separate. The projected set participates in paragraph and header or footer cache reuse comparisons. `crates/rdocx-oxml/src/drawing.rs:1697`, `crates/rdocx/src/document.rs:73141`, `crates/rdocx/src/document.rs:87543`, and `crates/rdocx-layout/src/engine.rs:5583`
- The layout shift is applied only after successful cached rendering of a qualifying inline occurrence in an admitted paragraph. It changes advance and paint translation without changing the cached shape dimensions. Anchored objects, cell and note paragraphs, embedded ordinary groups, and default or unsupported layout programs retain their existing paths. The positioned regression discriminates the case of the same relationship ID in distinct header and footer owners, missing layout selection with the relationship still present, and an unrelated layout part. It also checks package bytes across layout. `crates/rdocx-layout/src/engine.rs:23548`, `crates/rdocx-layout/src/engine.rs:23573`, `crates/rdocx/tests/regression_test.rs:446280`, and `docs/hld/08-rendering-spec.md:5212`
- Scoped native layout, parser, chart, and composition logs show the ordinary expected checks passing. I independently extracted the following-text positions from the retained direct native and exact product PDFs. All four admitted body, header and footer placements agree with the Word control, and the table position matches the prior product. The matching direct matrix covers only this spacing rule. `/private/tmp/rdocx-s100-f303-evidence/diagram-inline-advance-native.log:1`
- The worktree and evidence locations contain the active review and replay material. The test does not write source files. Lint and WASM results are recorded separately from the native replay.

## Final acceptance

The positive focused native spacing evidence remains applicable to the exercised literal namespaces. A2 and the native integrated portion of A-B1 remain open for the combined whole-page result. Internal measurements are omitted. `.claude/plans/F-303-design.md:79`
