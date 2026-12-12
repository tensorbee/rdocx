# F-X413c corrective nested table measurement fixture, all aspects, pass 4

Reviewed the working change against `f6716cfb7`. One existing Native integration fixture changes three lines in and three out.

**Verdict** 0 defects, 0 smells, 0 nitpicks.

Both tables in `crates/rdocx/tests/integration_test.rs:9390` and `crates/rdocx/tests/integration_test.rs:9407` have the same top and bottom margins and an eight-eighths-point bottom border. The test measures two different nested tables at the same width, then sets each outer row to the larger measured height rounded up to a twip at `crates/rdocx/tests/integration_test.rs:9474`. The layout contract at `docs/hld/08-rendering-spec.md:3687` and the calculation at `crates/rdocx-layout/src/table.rs:842` place vertical margins outside that row minimum. The corrected expectation at `crates/rdocx/tests/integration_test.rs:9486` consequently counts two authored margins and one exposed bottom border. Both fragment counts, equal height, absolute geometry, measurement ordering and bundled font diagnostics remain independently asserted.

The recorded canonical-library execution passed `independent_nested_tables_measure_to_one_final_height`. The original assertion omitted twelve points and failed on the same geometry. Correctness, contract, panics, OOXML, tests, structure and hygiene were checked. The fixture creates its document and layout in memory.
