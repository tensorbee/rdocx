# F-X244, all aspects, pass 2

**Reviewed**: `work/f-x244-codex` working diff at Base `c9161db2d4bdcba3b02bdabd467c8a76775fa3b9`, 18 tracked files, 951 insertions and 77 deletions. Independently checked binary diff SHA-256 `49031912272efd2f60c5c3aa2fb59a668f2006c3160ce04f07b8ae44e1af9a60`.
**Verdict**: 0 defects, 0 smells, 0 nitpicks.

## Defects

None. D1 is resolved. The layout walks typed source from the actual publishing path before the form-kind projection filters it. This covers notes, header and footer branches, text boxes, selected inline revisions and block, row and cell owners. The same syntax predicate is consumed for placed-field conversion in Native. Source IDs survive the result-local remap, and only emitted page provenance or actual placed body fragments activate a recorded marker error. Ordinary publication still has its original path. `crates/rdocx-layout/src/engine.rs:446`, `crates/rdocx-layout/src/engine.rs:514`, `crates/rdocx-layout/src/engine.rs:556`, `crates/rdocx-layout/src/engine.rs:653`, `crates/rdocx-layout/src/engine.rs:730`, `crates/rdocx-layout/src/engine.rs:1070`, `crates/rdocx-layout/src/engine.rs:2990`, `crates/rdocx-layout/src/engine.rs:5413`, `crates/rdocx-layout/src/lib.rs:379`, `crates/rdocx/src/document.rs:77780`.

D2 is resolved. All seven previously cited temporary patch construction files are absent. Remaining diagnostics, test logs, wheel and native artifacts support active sprint evidence. `.claude/reviews/F-X244-all-pass-1.md:19`, `.claude/scratch/F-X244-progress.md:35`, `.claude/scratch/F-X244-progress.md:49`.

## Smells

None.

## Nitpicks

None.

## Evidence and pending checks

- For D1 I reran a memory-only matrix with the final installed extension at SHA-256 `3d31ca9442acea7fc98309e573dbfae9dbc78ac28d7f32e520f902a5ecaeccaf`. Each fixture placed the control alone in a second paragraph of a normal footnote or endnote. Referenced text markers produced an unsigned signature, referenced picture markers refused with the exact offending tag, and both unreferenced variants produced ordinary byte equality for each note stream. The worker's prior installed RED and final four installed tests also cover active text boxes, tracked and accepted revisions, and omitted definitions. `crates/rdocx-py/tests/test_core.py:28935`, `crates/rdocx-py/tests/test_core.py:28986`, `.claude/scratch/F-X244-progress.md:29`, `.claude/scratch/F-X244-progress.md:47`.
- The appearance remediation keeps the field eligible for multiline editing. For one authored line, it measures whether the second soft-wrapped line can fit inside the actual widget height. When it cannot, the existing shaped runs are laid out without wrapping and fitted horizontally. Explicit line breaks and a viable soft-wrapped control still produce multiple painted baselines. The actual backend RED reports five glyph origins below the appearance box. Its six-case GREEN includes narrow rich, single-line and choice controls, both viable multiline controls and the five existing provider checks. `crates/oxml-pdf/src/writer.rs:555`, `crates/oxml-pdf/src/writer.rs:601`, `crates/oxml-pdf/src/writer.rs:613`, `crates/oxml-pdf/src/writer.rs:1375`, `crates/oxml-pdf/src/writer.rs:3779`, `docs/hld/08-rendering-spec.md:327`, `.claude/scratch/F-X244-progress.md:44`.
- I reran pinned pypdf inspection of the exact prior matrix and final matrix. In the rich widget, the ten glyphs now use a single baseline at y=5.1404076 inside BBox height 14.490784. The clipped y=-8.126302 baseline is gone. The field still carries `/Ff 4096`, `/V (Rich value)` and the same annotation rectangle. The editable, explicit multiline, choice and combo controls retained their values, geometry and glyph metrics. The final matrix hash matches the worker receipt. This is appearance-stream evidence. `.claude/scratch/F-X244-progress.md:48`, `crates/oxml-pdf/src/writer.rs:1389`.
- The frozen-source native and CLI exact cases and fresh installed Python cases passed. The final shared-input receipt covers Python and CLI for bundled and caller fonts, both ordinary and fillable. Their matching bytes under each policy and distinct caller-font output identify the affected routes. The ordinary off tests, provider replay, scoped lint, formatting and HLD checks remain applicable. Full installed typing and stubs, deterministic harness, WASM, packaging, workspace qualification and final PDF/A-2b, PDF/A-3b, PDF/UA-1 and native Reader and Preview qualification remain pending. No Cargo build or native viewer operation ran in the independent pass. `crates/rdocx-cli/src/commands.rs:834`, `crates/rdocx-py/src/document.rs:17892`, `crates/rdocx-py/src/document.rs:17968`, `.claude/scratch/F-X244-progress.md:46`, `.claude/plans/F-X244-design.md:48`.

## Not found

No additional correctness, contract, panic, OOXML, test, structure or hygiene findings. The three approved HLD files describe the public routes, selected source checks and actual appearance policy.
