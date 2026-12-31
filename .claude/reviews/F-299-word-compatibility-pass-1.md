# F-299, Word compatibility authoring, pass 1

**Reviewed**: Working diff at `1ecba12a26cda3420e948b6ae2fb2647d8a65f4c`, SHA-256 `3a9cc735e9676f958e38feaff1f17916a7d0ca6650b74bcab8b599871f9e4e8d`, 17 files, 1886 additions and 113 deletions.
**Verdict**: 4 defects, 0 additional spec or HLD mismatches, 0 smells, 0 nitpicks.

## Defects

### D1, the mandatory PNG preview need not contain decodable pixels

`crates/rdocx/src/document.rs:59022`, `crates/rdocx/src/document.rs:59109`, `crates/rdocx/src/epub.rs:4003`, `crates/rdocx/tests/regression_test.rs:443720`

The preview guard verifies PNG signature, chunk layout and CRCs. It records an empty `IDAT` as present, and the subsequent picture probe reads only metadata. An in-memory public call through the installed frozen wheel accepted a 1 by 1 RGB PNG with a valid header, checksums and `IEND`, and an empty `IDAT`. The ordinary blip then has no decodable preview. Qualify the actual pixels before staging either asset. Add a correctly framed but undecodable preview control beside the existing truncation case and check unchanged bytes on refusal.

### D2, two ordered drawings in one run are rejected as an ambiguous ordinal

`crates/rdocx/src/document.rs:2065`, `crates/rdocx/src/document.rs:2086`, `crates/rdocx-oxml/src/text.rs:21255`, `crates/rdocx/tests/regression_test.rs:443836`

A standalone VML rectangle immediately before an AlternateContent text box in the same `w:r` shares the modeled boundary with the wrapper. Both raw elements retain their own ordinal in the run and the wrapper occurs exactly once in the paragraph bytes. The F-299 merge rejects the entire lookup as an ambiguous source slot before considering the requested ordinal. The installed frozen Python route reproduced the refusal for ordinal 1. The supplied test uses separate runs and misses this combination. Preserve raw sibling order when a modeled boundary has multiple drawing slots, and assert the source-order cases in both directions, including a direct modeled drawing at the boundary.

### D3, a fallback with a second text story is accepted and erased

`crates/rdocx/src/document.rs:2175`, `crates/rdocx/src/document.rs:2190`, `crates/rdocx/src/document.rs:60116`, `.claude/plans/F-299-design.md:107`

After the first `w:txbxContent`, the span reader allows every subsequent descendant at depth five or deeper. It does not exit that admission state when the first text story closes. The installed frozen Python route accepted replacement against an imported fallback whose one VML shape has two textbox children, and the resulting package lost the second story. The same branch accepts unsupported VML children following the first textbox. Qualify one unique VML textbox and its own Word story, keep any intended opaque text-story contents separate from the fallback grammar, and refuse unsupported owner children without mutation.

### D4, the derived VML watermarks do not match native Word opacity

`crates/rdocx/src/document.rs:72293`, `crates/rdocx/src/document.rs:72321`, `crates/rdocx/src/document.rs:72537`, `crates/rdocx/src/document.rs:72546`, `crates/rdocx-oxml/src/header_footer.rs:147`, `.claude/plans/F-299-design.md:45`

The new explicit paired routes reuse `v:fill/@opacity` on both legacy shapes. The modern text writes Text Fill alpha and the modern image writes an image alpha effect. The integrator's native Word comparison of the prior candidate selected the forced VML fallback with placement intact. The text glyph core rendered at `(253,253,253)` versus `(236,236,236)` in the modern choice. The fallback image retained the fully opaque source green `(0,180,0)` where the modern counterpart rendered `(127,217,127)`. The intervening owner-fingerprint and single-reopen changes leave these paint producers intact. Gate the explicit paired output on actual branch agreement or refuse unsupported values. Retain local modern and legacy selection controls with distinct first and default header owners and preserve the earlier authoring defaults.

## Other aspects and evidence

- A1's positive fixture covers the physically owning header, the distinct PNG and SVG relationship targets, the body relationship with the same apparent ID, and reopening both modes. Both modes retain the PNG ordinary blip and the SVG extension. Word and LibreOffice SVG and PNG selection outputs exist for the prior candidate. The library's own ordinary picture projection remains the PNG. `crates/rdocx/src/document.rs:59212`, `crates/rdocx-oxml/src/drawing.rs:5771`, `crates/rdocx/tests/regression_test.rs:443682`, `docs/hld/08-rendering-spec.md:3935`.
- A2's single-wrapper and unknown-choice control compares the bytes on both sides of the modeled fallback splice. The new WPS/WPG choices bind their effective namespaces, the explicit compatible rectangle uses distinct fill and outline, and explicit unsupported group fallback refuses without reserving an identity. The omitted rich-text-box selector retains the existing VML pair. Prior native rectangle outputs support the bounded projection. `crates/rdocx/src/document.rs:1980`, `crates/rdocx/src/document.rs:59966`, `crates/rdocx/src/document.rs:60002`, `crates/rdocx/src/document.rs:60023`, `crates/rdocx/tests/regression_test.rs:443847`, `crates/rdocx/tests/regression_test.rs:443875`, `crates/rdocx/tests/regression_test.rs:443918`.
- The watermark normalization guard checks the exact previous producer fingerprint, permits only a single matching drawing ID splice within that owner, and recalculates the saved source fingerprint around the known change. Its use in both partial and full header renumbering leaves the original marker in place when externally altered. Both watermark publishers stage header creation and reopen the finished package once. The earlier text setter continues to select its paired form, the earlier image setter its modern form. `crates/rdocx/src/document.rs:1754`, `crates/rdocx/src/document.rs:12461`, `crates/rdocx/src/document.rs:46604`, `crates/rdocx/src/document.rs:72144`, `crates/rdocx/src/document.rs:72181`, `crates/rdocx/src/document.rs:72209`, `crates/rdocx/src/document.rs:72419`, `crates/rdocx/src/document.rs:72448`.
- The checked Python and WASM ownership routes and public selector types are present. The frozen wheel log reports three scoped Python tests and typing passed. The frozen npm log reports successful package inventory and public installed calls. Scoped strict Clippy passed. A-B1 still needs the integrated shared-input comparison and patched artifacts. Final Word and LibreOffice qualification remains open for the current source and the watermark cases. `crates/rdocx-py/python/rdocx/_rdocx.pyi:1706`, `crates/rdocx-py/tests/test_core.py:30383`, `crates/rdocx-wasm/src/lib.rs:122`, `crates/rdocx-wasm/src/lib.rs:149`, `scripts/sprint_workflow.py:161`.
- Whitespace passed on the frozen diff. Git reports no stray untracked worktree files at the freeze. No additional panic, structure or tracked hygiene finding.
