# F-300, Word charts, pass 5

**Reviewed**: Working binary diff from `25e14ec4abc807641fc06d48449c4f91def2bb3e`, SHA-256 `3f3f7205838e876f3c2529b5c60059f76bfa45bd3f5f5ddc29029734bc1f4b40`. The initial frozen digest was `d7e5898d518f3c3f7bd1fd4818be47b67ac26f2da3192eec9932a570beffdc05`. The confirmed successor corrects two namespace constant references in the marker unit test. Product code and the installed artifacts are the same across the two digests.
**Verdict**: FAIL. 1 defect, 0 spec/HLD mismatches, 0 smells, 0 nitpicks.

## Defects

### D7, a namespace-qualified marker loses retained shape properties during a symbol edit

`crates/oxml-chart/src/lib.rs:8550`, `crates/oxml-chart/src/lib.rs:8612`, `crates/oxml-chart/src/lib.rs:8625`, `crates/oxml-chart/src/lib.rs:2191`, `crates/oxml-chart/src/lib.rs:2203`, `.claude/plans/F-300-design.md:140`

The broadened marker projection accepts locally declared Strict chart and drawing namespaces. Its shape reader projects the sRGB value and checks a subset of the shape state, then the editing path replaces the entire marker from that smaller projection. On the exact installed Node candidate, a checked Strict line-series marker containing a valid `c:spPr/a:extLst/a:ext` producer payload can be changed from square to circle, but the serialized marker loses the extension. A second variant with `c:spPr bwMode="gray"` loses the omitted black-and-white mode during the same edit. A marker with the same Strict local declarations and only an sRGB fill edits successfully and serves as the positive control.

Keep the complete retained shape source during an authorized marker edit, or keep such shapes opaque and refuse before publication. The marker unit currently exercises a simple owned shape and a foreign namespace. Include a qualified shape containing retained producer markup or an unrepresented valid shape attribute, and verify preservation or byte-identical refusal through the public setter.

## Spec/HLD mismatches

None.

## Smells

None.

## Nitpicks

None.

## Reviewed evidence and remaining gates

- D4 is closed. Re-ran the installed exact Node package readbacks against seven Strict package cases and the Transitional controls. Generated scaling and legend scalars, rich text and font children remain in the Strict chart and drawing namespaces in shadowed and unshadowed scopes. Repeated edits preserve producer attributes. The data-plus-style case retains matching cached and workbook values across an existing and an added series, and style-only changes leave worksheet bytes exact.
- The native Strict text case verifies reopen, repeat mutation and refusal with byte-identical rollback for conflicting retained shape namespaces and unsupported retained Strict text color. The original Transitional namespace, child order and omitted-font cases also pass. D1, D2, D3 and D5 remain closed.
- The native chart suite passed ten cases. The successor marker unit, legacy chart workbook case, DrawingML text scope tests and Word/PowerPoint chart raster parity passed. The legacy PowerPoint data-only call still uses its prior serialization policy.
- D6 is closed. All five superseded implementation fragments are absent. The active fixture, tool and independent receipt directories remain local.
- Exact native Word and browser integration evidence is independent of this review verdict. Only this review record was written.
