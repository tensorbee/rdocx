# F-X413c, all, pass 1

**Reviewed**: working tree diff in `work/f-x413c-gemini` (`17 files changed, 1589 insertions(+), 203 deletions(-)`)
**Verdict**: 2 defects, 0 smells, 0 nitpicks

## Defects

### D1, Unbounded TIFF decode allocation and zero-dimension guard missing
`crates/oxml-pdf/src/image.rs:106-116`

`decode_tiff` constructs `tiff::decoder::Decoder::new(...)` without tighter decoding limits and does not reject `width == 0 || height == 0` or oversized pixel counts before calling `decoder.read_image()` and allocating output `Vec` buffers. A crafted LZW or Deflate compressed TIFF image with extreme dimensions could trigger a large heap allocation or emit a zero-dimension PDF image XObject. Configure explicit `tiff::decoder::Limits` (capping decoding buffer size, e.g. 64 MiB), reject zero dimensions and cap `pixel_count` before allocating.

### D2, Missing recursion depth guard in inline textbox layout
`crates/rdocx-layout/src/engine.rs:15868-15970`

`layout_inline_drawing` lays out `shape.text_body` and `shape.text` by calling `layout_paragraph_with_source_and_direction` and `table::layout_table_with_provenance`, which can recursively invoke `layout_inline_drawing` again when a document contains nested inline `wps:wsp` textboxes. An untrusted `.docx` with deeply nested inline textboxes could overflow the call stack. Guard inline shape recursion with an explicit depth bound (matching bounded nesting discipline) and add a regression test covering nested inline textboxes.

## Smells

None.

## Nitpicks

None.

## Not found

- `correctness`: checked `CT_RPr::merge_from` font-slot clearing, `map_font_name` case-insensitive and Cyrillic serif fallback, medial hyphen break rule, Word HTML paragraph auto-spacing, `w:contextualSpacing` collapse, list-marker `rPr` cascade with Windows Symbol metrics, pure superscript and whitespace line height, inline textbox field-marker stripping, floating multi-page table splitting with repeated header rows and table `trHeight`/overwide geometry. No additional defects found.
- `contract`: checked `.claude/plans/F-X413c-design.md`, `docs/hld/08-rendering-spec.md` and `docs/hld/12-testing-strategy.md`. All changes are general OOXML and Word layout rules backed by synthetic in-code regressions. Full `442/442` clean-subset scoring (`55.97 -> 62.09` in deterministic bundled font mode) and bundled-vs-native `color_sim` attribution are documented honestly in `docs/hld/12-testing-strategy.md`.
- `ooxml`: checked `crates/rdocx-oxml/src/drawing.rs`, `run_properties.rs` and `table.rs`. Unmodelled XML preservation and child element ordering remain intact.
- `tests`: checked all 6 new `fx413c_*` synthetic regression tests across `rdocx-oxml`, `oxml-layout`, `oxml-pdf` and `rdocx-layout`. Each tests concrete geometry, decoding or cascade behavior rather than aggregate pass counts.
- `structure`: checked `AGENTS.md` structural rules. Zero new traits, generics, crates, modules, files or feature flags introduced.
- `hygiene`: checked `git status --untracked-files=all`, `/tmp` and all new tests in the diff. Zero untracked or leftover ad hoc PDF/PNG/scratch files exist in the worktree or `/tmp` (only `/tmp/neurotic_docx_bench` remains as active retained benchmark corpus for open `F-X413d`/`F-X413e`/`F-X413`). All new unit tests operate purely in memory with zero disk writes.
