# F-291, all aspects, pass 5

**Reviewed**: Working diff on `work/f-291-codex` at `6a900454a7505d3349de9a3f8e20c22409b9cb40`. Fourteen files, 3,036 insertions and 41 deletions. Diff SHA-256 `e52710e1a6ec08f24b8b82b2592a703d1135e1437e3415bc5eebbd00d2fc04a3`.

**Implementer**: Codex, F-291 worker.

**Reviewer**: Codex, independent `close_audit` session.

**Verdict**: 0 defects, 0 smells, 0 nitpicks.

## Defects

Zero findings. D1 and D2 are resolved within the reviewed grid-preserving contract.

## Smells

Zero findings.

## Nitpicks

Zero findings.

## Acceptance evidence

- The physical property adapter at `crates/rdocx-oxml/src/properties.rs:947` reuses typed table and content-control slots and checks attribute values in the applicable parent and element context. Namespace qualification remains in the resolver at `crates/rdocx/src/revision.rs:8759`. Repeated singleton properties refuse at `crates/rdocx/src/revision.rs:8741`, while rows, cells, grid columns and members under typed controls remain repeatable. The regressions at `crates/rdocx/tests/regression_test.rs:437125` distinguish native shading from shading on a width, border from margin attributes, repeated typed structural collections from duplicate widths, and legitimate data binding from an unrelated qualified attribute on that binding.
- The cascade only checks custody for source that is actually being retired implicitly. The checks at `crates/rdocx/src/revision.rs:6680` and `:6851` skip the custody check while validating an explicitly discarded ancestor. The descendant validation and count still run. The regression at `crates/rdocx/tests/regression_test.rs:437221` rejects the independently selected nested cell atomically and verifies byte-identical output when selecting the outer deletion alone or together with that redundant descendant. Prior controls for opaque row, table, grid, and wrapped properties and unrelated revision selection remain in the named case.
- The sole-table paragraph is scoped to a qualified cell cascade retiring a direct body table with no other content except section properties at `crates/rdocx/src/revision.rs:6863`. The test at `crates/rdocx/tests/regression_test.rs:437201` verifies the surviving section and empty paragraph after acceptance and the unchanged table structure after rejection. I recomputed the native input and output SHA-256 from the retained files and matched `native-sole-table-result.json`. Word accepted the only cell marker and changed the body children from table and section properties to paragraph and section properties, with zero remaining markers.
- The exact final named Rust run in `/private/tmp/rdocx-s99-f291/pass4-body-final-green.log` passed all three tests, including the final body-anchor control. The earlier Python RED receipts retain the wrong-slot, typed binding, overlapping selection, duplicate singleton and sole-table failures. The previously confirmed native text and structural observations remain separate from the remaining authored native and final integrated gates.

## Not found

- **Correctness and contract.** No remaining discrepancy found between scoped tracked authoring, resolved contents and package custody in the reviewed physical owner paths. Existing grid-preserving boundaries and explicit owner checks remain applicable.
- **Panics.** No additional reachable panic found. The added terminal prefix uses the qualified body's parsed name. The custody traversal works over the existing parsed element tree.
- **OOXML.** No remaining unsupported attribute, opaque wrapper or child-order failure found in the reviewed counterexamples. Repeating structural owners and single property assignments follow their applicable rules.
- **Tests.** Exact named outcomes cover the prior failures, legitimate slot and collection controls, selected owner combinations and the Word-proven sole-table case.
- **Structure.** The table and control adapters now supply the typed property rules. No new unused abstraction found.
- **Hygiene.** Only required prior review files were untracked before this report. The checked temporary directories hold active scoped and native evidence.
