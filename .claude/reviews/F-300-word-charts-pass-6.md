# F-300, Word charts, pass 6

**Reviewed**: Working binary diff from `25e14ec4abc807641fc06d48449c4f91def2bb3e`, SHA-256 `eec318dcfb693a9ee06c8b46da5f7ae02fb40d06563741609579395f32f6026a`. 25 tracked files, 4,362 additions and 241 deletions. This pass re-reviewed D7 and the affected marker and trendline paths.
**Verdict**: PASS. 0 defects, 0 spec/HLD mismatches, 0 smells, 0 nitpicks.

## Defects

None. D7 is closed. Existing qualified markers are edited through their selected symbol and optional size scalar values and their unambiguous local sRGB value. The whole marker is written only for a new marker. Field ownership is checked against the edited chart's dialect. `crates/oxml-chart/src/lib.rs:2184`, `crates/oxml-chart/src/lib.rs:2217`, `crates/oxml-chart/src/lib.rs:2241`

## Spec/HLD mismatches

None. The setter preserves omitted fields and refuses a marker or trendline whose imported representation cannot be edited within the supported shape. `.claude/plans/F-300-design.md:137`, `crates/oxml-chart/src/lib.rs:2193`, `crates/oxml-chart/src/lib.rs:2200`

## Smells

None.

## Nitpicks

None.

## Reviewed evidence and remaining gates

- The native regression exercises both Strict and Transitional chart sources. It verifies the exact original marker envelope and producer extension after a symbol edit, then a separate size and color edit, with byte-identical workbook content. It also checks byte-identical refusal for an unsupported color and an imported named trendline. `crates/rdocx/tests/regression_test.rs:445666`
- Re-ran the exact installed Node package readback. The absent-marker fixture gains only the requested symbol before later size and color edits. Ordinary and producer-bearing markers preserve their prior size and color when omitted. The producer case retains its shape mode and extension in both output packages. The public refusal check leaves the original document bytes intact.
- The exact native log records eleven passing Word chart cases. The marker projection unit, legacy cache/workbook edit, and Word/PowerPoint chart raster parity passed. Strict and Transitional namespace readbacks, ordered ChartML children and the empty-font cases were rechecked on the installed output. D1 through D6 remain closed.
- No superseded scratch fragments have reappeared. The retained fixtures and captures serve active replay gates. Only this review record was written.
- Exact browser and Word parity rebind and integrated verification are separate gates.
