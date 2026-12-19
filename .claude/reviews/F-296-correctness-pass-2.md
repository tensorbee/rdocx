# F-296, correctness, pass 2

**Reviewed**: `work/f-296-codex` working diff against `788252e76e690c4063297794a15c38bbfe280ff3`. Fourteen files, 1,384 insertions and 82 deletions, SHA-256 `1a75f57c544b4e87af45c3f47da15fc2ecd29dafcaadfeb5d21f991922e76134`.
**Reviewer**: Codex, independent review agent.
**Verdict**: FAIL for the ordinary scoped criteria. One defect, zero smells, zero nitpicks. A296-3 remains excluded and was skipped.

## Defects

### D3, core XML changes a supplied carriage return into a line feed

`crates/oxml-core/src/core_properties.rs:125`, `crates/oxml-core/src/core_properties.rs:128`, `crates/rdocx/src/document.rs:74796`, `.claude/plans/F-296-design.md:19`, `.claude/plans/F-296-design.md:45`.

The context accepts XML-valid carriage returns and exposes the exact caller author. The new core writer uses `BytesText::new` and writes literal carriage returns so an ordinary XML consumer normalizes them to line feeds. The comment writer encodes the same characters in its attribute values and retains them after XML parsing.

On exact installed wheel `7888bd42caa743672cfaf0015c0179592383a0dea75e0a1ebe50dcbdeeae020a`, I passed authors `Ada\rBeta` and `Ada\r\nBeta` through the same context to core metadata, a root comment and its reply. An independent XML parser decoded both core author fields to `Ada\nBeta` for both inputs. The comment author fields decoded to the distinct exact supplied strings. Tabs, literal line feeds and XML punctuation passed the matched controls. Preserve the caller's exact author in the new core writer and assert the decoded external XML value in the regression. The current rdocx-only round trip can mask XML line-ending normalization.

## Prior findings closed

- D1 closed for physical imported core-property custody. The writer splices only qualified direct collaboration values into the actual source part. The exact checks preserve unrelated raw text and foreign or nested decoys, and retain already-present creator and created values. I replayed the supplemental fixtures on the exact wheel and confirmed the relocated relationship, BOM, self-closing value and empty-root cases. Duplicate qualified fields and opaque non-scalar modification values refused atomically. The ordinary whole-model setter remains separate. `crates/oxml-core/src/core_properties.rs:98`, `crates/oxml-core/src/core_properties.rs:276`, `crates/rdocx/src/document.rs:74778`, `crates/rdocx/tests/regression_test.rs:439760`.
- D2 resolved. Context authorship writes the selected canonical timestamp directly to both the primary and UTC attributes. I checked two matching `.123400Z` modern extension rows for a context-authored root and reply in each independent exact-wheel probe. The named controls cover the checked story route too, and prior explicitly supplied dates and legacy parent upgrade retain their established separate spelling. `crates/rdocx/src/comments.rs:87`, `crates/rdocx/src/comments.rs:3227`, `crates/rdocx/src/comments.rs:3536`, `crates/rdocx/tests/regression_test.rs:439857`.

## Evidence and pending gates

- The five scoped Rust regressions, three core-property units, five installed F-296 cases and seven ordinary compatibility cases passed. The isolated RED receipts cover the exact earlier source. Strict typing and affected Clippy passed. The UTC/C and Auckland/France processes agree on date cache `2025-12-31` and package SHA-256 `98e97eb0a834f916017fb08fbe389900a372debf69d44bc0bd91231b76b73f18`. `/private/tmp/rdocx-s99-f296-pass1/rust-green.log:12`, `/private/tmp/rdocx-s99-f296-pass1/final-python.log:1`, `/private/tmp/rdocx-s99-f296-pass1/final-determinism-compare.log:1`.
- The ordinary integrated gate is pending. No other finding in the reviewed ordinary scope. The frozen diff passed `git diff --check` and matched the captured patch. Independent probes used in-memory packages. `.claude/plans/F-296-design.md:67`, `.claude/plans/F-296-design.md:99`.
