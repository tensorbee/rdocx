# F-301, Word SmartArt authoring, pass 2

**Reviewed**: Working binary diff against standalone extraction `68d340f9d871b6b0d5f8640ad1ea1f74680fb918`, SHA-256 `bf6dcaf97d3f6a3302348241dea40ae7a54de3ab9b97f131ad9262c4f56489c3`. 19 tracked files, 2,605 additions and 95 deletions. This pass re-reviewed D1, D2 and D3.
**Verdict**: FAIL. 1 defect, 0 spec/HLD mismatches, 0 smells, 0 nitpicks.

## Defects

### D2, template and renderer disagree when a data model contains both cache extension forms

`crates/rdocx/src/document.rs:3742`, `crates/rdocx/src/document.rs:3751`, `crates/oxml-drawing/src/diagram.rs:1082`, `crates/rdocx-oxml/src/drawing.rs:1728`, `crates/rdocx-oxml/src/drawing.rs:1736`, `crates/rdocx/src/document.rs:87558`

The new projection ignores a cache lookalike nested inside a producer wrapper. It still disagrees with authoring about direct extension ownership. Given an admitted `dgm:extLst` containing the standard `a:ext` and a direct legacy `dgm:ext` with the same cache extension URI and a `dsp:dataModelExt`, the template counts only the standard marker. Its lower-level typed data reader also ignores the legacy marker. Authoring can retain and publish both wrappers. The revised renderer counts both markers and returns no drawing once it encounters the second.

The prior installed wheel accepted and inserted this mixed fixture, and the mutation and qualification path is unchanged for that source in Pass 2. The exact Pass 2 rendering outcome follows from the duplicate-marker branch cited above. The earlier wheel already lost rendering when the legacy marker appeared first. Establish one selection policy for the checked template and the renderer, while keeping the legacy-only read control. Cover canonical-only, legacy-only, and mixed wrappers in a control that checks visible output or prepublication refusal with byte-identical rollback.

## Spec/HLD mismatches

None.

## Smells

None.

## Nitpicks

None.

## Reviewed evidence and remaining gates

- D1 is closed. The incoming-edge guard compares normalized OPC part identity for both selected parts, including the package relationship group. The exact native regression independently redirects the data and cache roles through a case alias, inventories both occurrences, and verifies byte-identical refusal. The existing exclusive edit controls still pass. `crates/rdocx/src/document.rs:72973`, `crates/rdocx/tests/regression_test.rs:446168`
- The original D2 vendor-wrapper case now retains exact opaque bytes and produces the selected diagram's edited text in header layout. The scoped legacy drawing parser control also passes. The finding above concerns two direct, recognized extension forms rather than a descendant lookalike. `crates/rdocx/tests/regression_test.rs:445955`, `crates/rdocx-oxml/src/drawing.rs:9447`
- D3 is closed. The seven named superseded implementation fragments are absent. The active probe, build and receipt artifacts remain available.
- The frozen native batch passed 17 cases, including six Word diagram cases and eleven retained chart cases. Exact installed package rebuilds and Word and browser replays were pending at review. Prose, skill drift and whitespace checks passed. Only this review record was written.
