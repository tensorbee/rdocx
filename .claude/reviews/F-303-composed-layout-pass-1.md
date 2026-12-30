# F-303 composed Word layout microscope pass 1

**Reviewed** the 11-file working diff with 983 insertions and 121 deletions against `9fc9399d930e361ee9c273c886636a9e2c4b1b43`. The binary diff SHA-256 at review entry and exit was `00d7b7712026790b6e0bd4564426552a0619e6765d2ad689d8d8c98bffc357b4`.

**Verdict** 2 defects, 0 spec or HLD mismatches independent of the defects, 0 smells, and 0 nitpicks. The native Word comparison separately remains an open final acceptance gate.

## Defects

### D1. Equivalent namespace declarations select different drawing branches

`crates/rdocx-oxml/src/drawing.rs:1644`, `crates/rdocx-oxml/src/drawing.rs:1434`, and `crates/rdocx-oxml/src/drawing.rs:3356`

The new Choice selector compares raw resolver bytes to supported namespace URIs. XML character references in a namespace declaration have already established an equivalent namespace name at the XML level and must be decoded before URI comparison. The nearby branch scope snapshot decodes these namespaces, so admission and projection can disagree. The selector is shared by run-level and grouped drawing alternatives.

An in-memory mutation of the existing footer fixture, exercised through the installed Python wheel, reproduced the failure. Binding a Choice-local prefix to the literal WordprocessingShape URI painted the modern branch. Changing only the namespace spelling from `wordprocessingShape` to `wordprocessing&#x53;hape` painted the legacy fallback and yielded the same raster as an unsupported namespace control. Restore the same modern selection for both equivalent URI spellings and keep the unsupported control and preserved branch bytes.

### D2. Superseded source-rewrite helpers remain on disk

`/private/tmp/rdocx-s100-f303-evidence/qualify-drawing-choice.py:79` and `/private/tmp/rdocx-s100-f303-evidence/qualify-note-and-decoration.py:61`

These one-shot helpers rewrite earlier source layouts in place using literal replacements. The frozen diff already contains their changes. They do not produce or replay qualification evidence, so the microscope hygiene rule requires their cleanup. The worktree has no unrelated untracked files. Active package, render, and replay evidence remains available.

## Other paths examined

- Physical footnote and endnote relationships select the same owner scope for measurement and paint. The native test gives the body and notes overlapping relationship IDs with distinct media to reject body-scope fallback. `crates/rdocx-layout/src/notes.rs:230`, `crates/rdocx/src/document.rs:87502`, and `crates/rdocx/tests/regression_test.rs:447264`
- Inline rich text-box ownership extends the physical capture and binds through the selected drawing. The source registry maintains inline and anchored identities separately. The composed regression checks the reopened layout source and the structure controls still exercise skipped alternates and an anchored owner. Decorative drawing paint remains present while the description is excluded from Figure projection. `crates/rdocx/src/document.rs:37654`, `crates/rdocx-layout/src/engine.rs:1200`, `crates/rdocx-layout/src/engine.rs:19623`, `crates/rdocx-layout/src/engine.rs:23654`, `crates/rdocx-layout/src/engine.rs:25935`, and `crates/rdocx/tests/regression_test.rs:446929`
- The bounded downscaled-cache fit leaves source markup available for round-trip and retains ordinary group behavior. The composed compatibility test checks deterministic selection and preserved branch payloads. The Python and WASM regressions exercise existing public authoring and PDF APIs with note-owned media and decorative paint. The HLD describes the same projection boundaries and declares the independent comparison gate. `crates/rdocx-layout/src/engine.rs:24700`, `crates/rdocx/tests/regression_test.rs:447162`, `crates/rdocx-py/tests/test_core.py:30728`, `crates/rdocx-wasm/src/lib.rs:2581`, and `docs/hld/12-testing-strategy.md:6353`

## Final acceptance remains open

The local native composition and structure controls, Python cases, and installed npm replay passed in the retained logs. The paired package report records agreement across installed product routes. That evidence supports the local parts of A1 and A-B1. The Word comparison still shows whole-page and chart and SmartArt placement or label differences. It does not satisfy A2 or the native and integrated portion of A-B1. This pass does not qualify sprint completion. The acceptance requirements are at `.claude/plans/F-303-design.md:79` and `docs/hld/12-testing-strategy.md:6364`.

Local evidence is `/private/tmp/rdocx-s100.HQ2ELm/target/s100-f303-oracle/f303-native-sized-composed-layout-comparison.json` with SHA-256 `320011da6268abe8509db5524b858a4949e765cf55741730b3f3b4a9934cf534`. Internal comparison measurements are omitted.
