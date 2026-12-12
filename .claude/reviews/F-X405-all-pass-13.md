# F-X405 revision listing and retained Body declarations, pass 13

Reviewed one working test file at de390ba3888e8f2fc004a3f159b0dc0e1a20c294. The diff has 12 additions and 9 deletions. Its binary SHA-256 is d8ee4d0d65362340125706ef073b135792d19d53abf1ea0fbdc018b5360cb3c3.

**Verdict** 1 defect, 0 smells, 0 nitpicks.

## Defect

- **D1. The modified public test cannot compile.** The directory moves into the existing guard at `crates/rdocx/tests/regression_test.rs:31148`. The new call to remove the directory borrows that moved value at `crates/rdocx/tests/regression_test.rs:31160`. Rust reports E0382 in canonical-revision-scope-client-build.log. Remove the two manual cleanup calls. The existing guard owns the directory and removes its contents on drop at `crates/rdocx/tests/regression_test.rs:438`.

## Other aspects

Correctness, contract, panics, OOXML, tests, structure and hygiene have no further findings. The old positive fixture retains the Word alias on the Body, paragraph or run at `crates/rdocx/tests/regression_test.rs:31085`. The Body variant now reaches the same saved revision ownership, reject and accept checks at `crates/rdocx/tests/regression_test.rs:31162` and `crates/rdocx/tests/regression_test.rs:31186`. Its independent conflict case supplies an explicitly foreign relationship namespace at `crates/rdocx/tests/regression_test.rs:31135`, checks the listed and accepted error and retains the output sentinel at `crates/rdocx/tests/regression_test.rs:31158`. This agrees with the classifier at `crates/rdocx/src/document.rs:3456`. The original refusal assertion failed on a successful public listing. The reviewed successor reached the compiler error before executing.
