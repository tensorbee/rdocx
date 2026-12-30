# F-301, Word SmartArt authoring, pass 3

**Reviewed**: Working binary diff against standalone extraction `68d340f9d871b6b0d5f8640ad1ea1f74680fb918`, SHA-256 `c996d202709487c16fdf5155ce7748cea2be1c63b02b009a90cbe6e2475e3d95`. 19 tracked files, 2,716 additions and 95 deletions. This pass re-reviewed the cache locator and prior shared-part and scratch controls.
**Verdict**: PASS. 0 defects, 0 spec/HLD mismatches, 0 smells, 0 nitpicks.

## Defects

None. D2 is closed. Template validation, inventory and adoption, the reopen check after cache relationship remapping, and Word layout now use the same qualified cache marker. It recognizes each supported direct extension form and requires one matching marker. The template records the selected attribute's source range. Insertion replaces that value within the original opening tag, and later node edits retain it. `crates/rdocx-oxml/src/drawing.rs:1704`, `crates/rdocx/src/document.rs:3743`, `crates/rdocx/src/document.rs:3848`, `crates/rdocx/src/document.rs:72668`, `crates/rdocx/src/document.rs:72874`, `crates/rdocx/src/document.rs:87548`

## Spec/HLD mismatches

None.

## Smells

None.

## Nitpicks

None.

## Reviewed evidence and remaining gates

- The new native test inserts, reopens, adopts, and edits diagrams from modern and legacy cache markers. It compares the resulting marker with the original quote and wrapper syntax and checks visible header text after editing. The duplicate-modern and mixed cases reject template acquisition and editing with byte-identical rollback, and render no cache from either candidate. The existing producer-wrapper test keeps the opaque source bytes and the intended diagram text. `crates/rdocx/tests/regression_test.rs:445955`, `crates/rdocx/tests/regression_test.rs:446060`
- D1 remains closed. The OPC-normalized incoming-edge guard still protects both data and cache for independent relationship aliases. D3 remains closed. The seven superseded implementation fragments are absent. The active probes and receipts remain available. `crates/rdocx/src/document.rs:72963`, `crates/rdocx/tests/regression_test.rs:446274`
- The exact native batch passed 18 cases, including seven Word diagram cases and eleven chart controls. The existing strict and transitional parser regression and four policy tests passed. Exact installed package rebuilds and Word and browser replays had separate pending evidence at review. Prose and whitespace checks passed. Only this review record was written.
