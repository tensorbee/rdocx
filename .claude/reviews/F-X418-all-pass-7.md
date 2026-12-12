# F-X418 cached and live TOC targets, pass 7

Reviewed one working test file against 045febf32983333863adcdda5b52e8d01d9b5d42, with 31 additions and 4 deletions. Its binary diff SHA-256 is 028b5874cc663ae2938c193d51672a3f169b5fdf27c074404f6916f560f9c3db.

**Verdict** 0 defects, 0 smells, 0 nitpicks.

**D1 closed.** The helper reads the actual saved package at `crates/rdocx/tests/regression_test.rs:10418`. Each requested cache must occur once. It replaces only that text in the main XML, updates that one OPC part and reopens the serialized package at `crates/rdocx/tests/regression_test.rs:10426`. Both real callers supply the rebuilt bytes. The accepted-wrapper case retains its bookmark check and cached rendering before it requests the one empty result at `crates/rdocx/tests/regression_test.rs:14334`. The four nested heading owners still require literal page-one display values 2, 3, 4 and 5 at `crates/rdocx/tests/regression_test.rs:14696`. The uncached comparison uses the same rebuilt package at `crates/rdocx/tests/regression_test.rs:14699` and reads each positioned live target name from its layout at `crates/rdocx/tests/regression_test.rs:14708`.

Correctness, contract, panics, OOXML, tests, structure and hygiene have no findings. The two fixtures now share the actual in-memory package transformation. The source of every numbering and style part stays the same between cached and uncached planning. Both compiled successor cases passed in 1.69 seconds against the pinned canonical libraries. The earlier fresh-package runs have separate evidence. The final diff check passed, and the generated samples directory is absent.
