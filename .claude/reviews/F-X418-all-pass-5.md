# F-X418 explicit TOC rebuild with extreme geometry, pass 5

Reviewed the unstaged two-file diff against the index at 8ff3144ed, with 14 additions and 8 deletions. Its binary SHA-256 is dce14ec2c1dccecbfac2d7c3c3890f2cd8572819990c3c7606954e6d85bb3e9d.

**Verdict** 0 defects, 0 smells, 0 nitpicks.

The original signed-extreme page width and margins remain at `crates/rdocx/tests/regression_test.rs:12674`. An explicit rebuild needs the deterministic layout at `crates/rdocx/src/field.rs:4202`, which enforces the 288000-twip limit at `crates/rdocx-layout/src/engine.rs:17781`. The changed test checks the reported width, limit and identical package bytes at `crates/rdocx/tests/regression_test.rs:12677`. On the same document, plain insertion at `crates/rdocx/tests/regression_test.rs:12686` reaches the existing checked width conversion and 9360-twip fallback at `crates/rdocx/src/document.rs:61163`. The assertion locates the newly generated tabbed heading and reads its real tab property at `crates/rdocx/tests/regression_test.rs:12690`. The earlier valid three-entry rebuild continues to compare its public records to the existing Word values at `crates/rdocx/tests/regression_test.rs:12577` and preserves the unrelated producer style at `crates/rdocx/tests/regression_test.rs:12594`. The HLD at `docs/hld/08-rendering-spec.md:3719` agrees with both paths.

The old test reached the actual geometry error while unwrapping a successful rebuild. The current compiled regression source passed the full localized TOC test against the pinned canonical libraries in the four-case group. Correctness, contract, panics, OOXML, tests, structure and hygiene have no findings. The added assertions use the existing in-memory package and create no files.

The formatter wrapped the error method chain at `crates/rdocx/tests/regression_test.rs:12680`. Reversing that whitespace edit in memory reproduced the reviewed test blob d662c159e33cb4c91e61b3e26a20e17eb10a9637. The HLD blob remained dc430adb6. The final two-file diff against c3bf25088 has 16 additions and 8 deletions, with binary SHA-256 40b773b4e7fa56b7b128a245eabf07ed5c89cce6d844837ec2de1298e4d83c86. The zero-finding verdict applies.
