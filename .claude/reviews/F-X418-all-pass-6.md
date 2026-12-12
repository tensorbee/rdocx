# F-X418 cached and live TOC targets, pass 6

Reviewed one working test file against 045febf32983333863adcdda5b52e8d01d9b5d42, with 24 additions and 1 deletion. Its binary diff SHA-256 is dbd1ac43cdf149d485876f2d73f8fcd4df91b9e875492da8d2a45ea3603caa64.

**Verdict** 1 defect, 0 smells, 0 nitpicks.

## Tests

- **D1. The uncached comparison discards the rebuilt package's styles.** After changing four unique result texts in the physical main part at `crates/rdocx/tests/regression_test.rs:14690`, the test passes those bytes to `document_with_field_parts` at `crates/rdocx/tests/regression_test.rs:14695`. That helper creates a fresh default package at `crates/rdocx/tests/regression_test.rs:10385`. The real rebuild resolves or adds TOC entry styles at `crates/rdocx/src/field.rs:3838` and creates the missing TOC1 style at `crates/rdocx/src/field.rs:18844`. The default style sources at `crates/rdocx/src/document.rs:33020` omit this generated entry style. Reopen the actual rebuilt package, changing only its main XML. This holds the style and every other package part fixed when the uncached branch drives live pagination.

## Other aspects and execution

Correctness, contract, panics, OOXML, structure and hygiene have no other findings. The original four TOC entries and bookmark owners are checked at `crates/rdocx/tests/regression_test.rs:14628` and `crates/rdocx/tests/regression_test.rs:14661`. The new saved-layout check counts all numeric displays on the first page and requires the four stored numbers to paint without a live target at `crates/rdocx/tests/regression_test.rs:14679`. The uncached layout still requires the actual four positioned target names and values at `crates/rdocx/tests/regression_test.rs:14710`. Both current selectors passed using the pinned canonical libraries. The test runs in memory. The active temporary build and logs support the corrective verification.
