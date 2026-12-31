# F-300, Word charts, pass 2

**Reviewed**: Working binary diff from `25e14ec4abc807641fc06d48449c4f91def2bb3e`, SHA-256 `b7cec6ecbe4d7bc88c81e176c932ed6bd97fca04b11477342b70ad7b1590053d`. 24 tracked files, 3,223 additions and 197 deletions.
**Verdict**: FAIL. 3 defects, 0 spec/HLD mismatches, 0 smells, 0 nitpicks.

## Defects

### D3, simultaneous appearance insertions violate ChartML child order

`crates/oxml-chart/src/lib.rs:1873`, `crates/oxml-chart/src/lib.rs:1888`, `crates/oxml-chart/src/lib.rs:2021`, `crates/oxml-chart/src/lib.rs:2082`, `crates/oxml-chart/src/lib.rs:2246`

The splice planner uses source offsets. When multiple absent children share an offset, the stable sort emits them in caller order. On the installed successor Node package, a checked single-series bar edit with a palette and linear trendline writes `spPr, trendline, dPt, dPt, dPt, cat, val`. ChartML requires the points before the trendline, as in the existing series writer at `crates/oxml-chart/src/lib.rs:7631`. The same call with a number format and tick-label font writes the value axis as `axId, scaling, delete, axPos, txPr, numFmt, crossAx`. The number format must precede text properties, as in the existing axis writer at `crates/oxml-chart/src/lib.rs:10661`. Both combinations return successful serialized DOCX output. Use schema order for collocated insertions, and inspect the ordered child sequence in a regression combining both pairs.

### D4, empty modeled chart parents refuse ordinary appearance edits

`crates/oxml-chart/src/lib.rs:1759`, `crates/oxml-chart/src/lib.rs:2052`, `crates/oxml-chart/src/lib.rs:2206`, `crates/oxml-chart/src/lib.rs:11065`, `crates/oxml-chart/src/lib.rs:14204`

The source inserter requires an existing end tag. The reader recognizes both empty and expanded ChartML elements. In the installed successor Node package, replacing the bar axis scaling body with valid `<c:scaling/>` allows reopening and inventory, but setting `yLogBase: 10` fails with “appearance parent has no editable children”. The equivalent imported `<c:legend/>` refuses `legendPosition: "b"` for the same reason. Empty modeled parents have no opaque child content, and the existing chart parser accepts both spellings. Expand these elements during insertion while retaining any source attributes and namespace bindings. Compare empty and expanded spellings and include a same-owner style-only edit.

### D5, empty font options mutate chart structure and snapshot state

`crates/rdocx-wasm/src/lib.rs:880`, `crates/oxml-chart/src/lib.rs:1528`, `crates/oxml-chart/src/lib.rs:2021`, `crates/oxml-chart/src/lib.rs:2182`, `crates/oxml-chart/src/lib.rs:2202`, `.claude/plans/F-300-design.md:140`

Every `ChartFont` member is optional. An empty font object is admitted as a populated option. On the installed successor Node package, both `legendFont: {}` and `tickLabelFont: {}` change serialized bytes while the chart categories, names and values stay identical. The legend route can add a default right legend and the axis route adds empty text formatting nodes. The approved contract says omitted fields retain source formatting. An option with all properties omitted should leave that appearance unchanged and preserve a stable no-op occurrence when the editable data also matches. Exercise the same case on both missing and existing style nodes.

## Spec/HLD mismatches

None. H1's policy is now explicit in the plan and chart and binding HLDs. A separate Word editing route applies provided style fields while preserving the legacy data-only caller. D3 through D5 track implementation defects against that clarified policy.

## Smells

None.

## Nitpicks

None.

## Reviewed evidence and remaining gates

- D1 is closed. Checked paragraph measurement now selects the physical footnote or endnote part for charts while retaining existing measurement behavior for media and grids. The passing focused regression exercises both note streams with no chart collision and with a conflicting main-part chart whose unsupported number format gives it a distinguishable diagnostic.
- D2 is closed. Both Python snapshot declarations are final and factory-only. The typing smoke includes constructor and subclass rejection cases.
- The scoped native log records seven passing Word chart regressions. Existing local native cases retain outer chart and point extensions, old style on a data-only update, workbook bytes on an explicit style-only update, and refusal of a conflicting imported crossing. The old shared replacement and Word/PowerPoint raster-parity cases also passed. Installed wheel and Node logs show application of explicit styles and preservation of omitted appearance in their exercised scenarios. Those controls do not combine the missing property slots, empty owner elements, or empty font objects reproduced above.
- The prior native Word and Chrome receipts pinned to Pass 1 do not establish parity for this enlarged appearance editor. Exact Word and browser replay and integrated gates are separate from this review verdict.
- No additional atomicity, source preservation, unrelated scope, or workspace hygiene finding. Only this review record was written.
