# F-X322 implementation microscope, pass 3

**Reviewed**: the S96.2 integration test, design amendment and archive measurements against `83db5d7c983247e3a2ccd1c46bbed580f55bd49f`.
**Reviewer**: Codex, independent read-only review of the integrator's patch.
**Verdict**: 0 defects, 0 smells, 0 nitpicks.

The embedded Corpus Sans render still compares with a direct Carlito request before fixture preparation. Embedding the face enables the document's `embedTrueTypeFonts` setting. Removing the face leaves that setting in place. The test removes the embedded regular face, clears the alternate name and explicitly disables font embedding before LibreOffice conversion. See `crates/rdocx/src/document.rs:72416`, `crates/rdocx/src/document.rs:72468`, `crates/rdocx/tests/integration_test.rs:2576`, `crates/rdocx/tests/integration_test.rs:2584` and `crates/rdocx/tests/integration_test.rs:2593`.

The reopened package must lack `word/fonts/font1.odttf`, and the direct Corpus Sans font-table entry must lack `embedRegular` and the Carlito alternate. Its PNG must match the explicit absent-family reference, which must differ from the embedded render. The comparisons distinguish the two font source paths without depending on the exporter dropping an input font. The patch is limited to the test fixture, the design amendment and the archive measurements. See `crates/rdocx/tests/integration_test.rs:2633`, `crates/rdocx/tests/integration_test.rs:2658` and `crates/rdocx/tests/integration_test.rs:2668`.

Hosted run `49523837537`, Rust 1.93 job `152470860451`, failed the embedded-part absence assertion after the pinned LibreOffice 26.2.5.2 round trip on Linux. The original fixture had passed on macOS. The integrator observed a pass for the final corrected exact case on macOS with Rust 1.93 and pinned LibreOffice. The fresh hosted Linux result remains pending. See `.claude/plans/F-X322-design.md:669`.

The final archive remeasurement returned 6,130,545 compressed bytes and 66,361,971 member bytes across 37 members. The README and measurement script agree exactly. The 636-byte member increase matches the integration test file delta. See `README.md:44` and `scripts/readme_doctests.py:412`.
