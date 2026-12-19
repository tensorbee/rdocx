# F-X427, all aspects, pass 1

**Reviewed**: Working tree on work/f-x427-codex at Base 59418ad3a, five files, 152 insertions and 16 deletions. Canonical plan revision c0de2f1cc and the later factual ruby consumer clarification at 1547372d7 apply. Independent Codex orchestration review of implementation by the watermark worker.

**Verdict**: 0 defects, 0 smells, 0 nitpicks.

## Defects

None.

## Smells

None.

## Nitpicks

None.

## Not found

- Correctness. The signed integer divides by 4096 once after character-mode selection at `crates/rdocx-layout/src/engine.rs:14099`. The independent line pitch uses the original twip conversion. Plain, hyperlink and segmented paths continue through the same advance helper at `crates/rdocx-layout/src/engine.rs:21324`. A dedicated ruby branch still constructs its own annotation measurement. Direct paragraph merge, inherited effective paragraph behavior and individual run eligibility did not change.
- Contract. The arithmetic matches the primary CharacterSpace definition and the same-input Word differential. The output remains a signed point delta. Existing parsed/written integer, type and public signatures remain unchanged. The worker acknowledged the signed-only revision before applying the conversion.
- Panics. The arithmetic safely covers the full signed storage range. No new indexing, parsing or resource allocation occurs in production. The glyph walk and assertions are test-only with bounded inputs.
- OOXML. `crates/rdocx-oxml/src/document.rs:23735` changes documentation only. Existing parse/write code preserves raw signed values. The test-model XML and ordinary reopening exercise layout and retention. Separate generated DOCX sources passed the pinned Open XML SDK for Office2019 and Office2021.
- Tests. The retained Base RED shows the wrong second glyph origin on the signed -842 fixture. The three focused GREEN tests cover measured signed spacing, complete glyph inventory, direct paragraph and run distinction, segmented/link context, unaffected ruby and raw reopening. The 12-case grid integration gate passed with only the expected grid-bearing digest changed at `crates/rdocx/tests/integration_test.rs:23918`. Old and candidate receipts cover its unchanged sibling digests. Final same-source native/candidate PDF qualification and the integrated deterministic harness remain explicit.
- Structure. One production line corrects the unit. The test helpers construct the bounded source once per selected input and inspect its visible glyphs. There are no new product abstractions or cross-family dependencies.
- Hygiene. The initial review tree had only the five tracked feature edits. Worker progress and named native, RED/GREEN and Clippy receipts are active handoff evidence. The new tests use in-memory source and layout and produce no temporary files.
