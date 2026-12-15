# F-X333, final changed-material review, pass 8

**Reviewed** `reviewed-candidate-f333-pass8.patch` against `d72757da1`, SHA-256 `bc1e5694e8f6659b5c9f1b5445da0e08b3802ed11da18a36d95e42279315994b`. Ten files, 4,754 insertions and 1,510 deletions. The digest and reverse-apply check matched the scratch source. The only change from pass 5 is in one Lower test.

**Verdict** 0 defects, 0 smells, 0 nitpicks.

## Findings

No new code or hygiene findings. The test reads a genuine ordinary Main Field in the same operation as the paid Header copy, materializes and rereads the Main source, then checks positive copied Field demand at `crates/rdocx-oxml/src/document.rs:57456` and `crates/rdocx-oxml/src/document.rs:57470`. It derives the maximum attempts from the measured remaining ledger at `crates/rdocx-oxml/src/document.rs:57478`. The control verifies the exact inner refusal and then verifies the paid repeat returns the same sticky payload at `crates/rdocx-oxml/src/document.rs:57487`. The exact candidate test passed at `f333-pass8-lower.log:7`.

Pass 5 production and integration test bytes are unchanged. Its six Native controls and both aggregate bank runs apply to this test-only change, as recorded in `f333-pass5-native.log:10`, `f333-pass5-bank.log:5` and `f329-pass5-bank.log:5`. Prior product findings remain closed. The patch includes no debug trace switch, local path, disk-writing helper or trailing whitespace. The scratch source has no private `target` or `samples` directory, and the abandoned replay helper remains absent.

## Separate decision

The user callback-location decision remains pending. The code verdict covers the exact frozen candidate and grants no separate contract approval. No product edits or builds were performed in this review.
