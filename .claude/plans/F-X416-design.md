# F-X416, Expose rich headers and footers, paragraph bookmarks, field-char runs and left borders on the Word facade

**Status**: completed
**Sprint**: S96.2
**Size**: M
**Depends on**: none

## Problem

Issue #457 (`rscarson`, items 8 to 10 and theming notes) identified concrete Word facade gaps in `crates/rdocx`:
1. **Rich headers and footers**: `Document::set_header(&mut self, text: &str)` (`crates/rdocx/src/document.rs:49716`) is plain-text-only even though internal `set_header_footer_part` (`crates/rdocx/src/document.rs:51003`) already installs a `CT_HdrFtr` built from `Vec<CT_P>`. Callers cannot pass multi-run/styled/field-bearing paragraphs for default or first-page headers/footers.
2. **Paragraph bookmarks and raw field-char runs**: `CT_P` already supports `bookmarkStart`/`bookmarkEnd` and field-char runs (`begin`/`instrText`/`separate`/`end`), yet facade `Paragraph` (`crates/rdocx/src/paragraph.rs`) does not expose bookmark insertion or field-char run builders needed to author custom `PAGEREF` / TOC paragraphs.
3. **Paragraph left border**: `Paragraph` exposes `border_all` and `border_bottom` (`crates/rdocx/src/paragraph.rs:1705-1735`), but lacks `border_left` / `set_border_left` / `border_left_with_space` even though `CT_PBdr.left` already exists in `rdocx-oxml`.
4. **Theming ergonomics notes**: `Document::new()` pre-installs built-in styles (`Normal`, `Heading1` to `Heading9`, `Title`, `Quote`, `Caption`, `TableGrid`), making `add_style` fail with "style already exists" when users want `set_style`. `docDefaults` (Calibri 11 pt, 8 pt space-after) has no facade setter. `Paragraph::section_landscape()` (`crates/rdocx/src/paragraph.rs:1833-1844`) hardcodes US Letter (`15840 x 12240` twips) with no size-preserving or custom-page variant. and authored hyperlinks carry no `Hyperlink` character style by default.

## Spec reference

- `docs/hld/04-opc-and-packaging.md`, "WordprocessingML parts and headers/footers".
- `docs/hld/10-bindings-spec.md`, "Word facade API".
- `docs/hld/12-testing-strategy.md`, "The hash harness".

## Approach

All additions are strictly additive methods on existing `rdocx` types (no new crate, module, trait or breaking signature change):
1. **Rich headers and footers (`crates/rdocx/src/document.rs`)**:
   - Add `pub fn set_header_paragraphs(&mut self, paragraphs: Vec<Paragraph>)`, `pub fn set_first_page_header_paragraphs(&mut self, paragraphs: Vec<Paragraph>)`, `pub fn set_footer_paragraphs(&mut self, paragraphs: Vec<Paragraph>)` and `pub fn set_first_page_footer_paragraphs(&mut self, paragraphs: Vec<Paragraph>)` (reusing the existing `set_header_footer_part` install/serialize path and setting `titlePg` when a first-page variant is installed). Keep `set_header(&str)` / `set_footer(&str)` unchanged.
2. **Facade `Paragraph` bookmark and field-char helpers (`crates/rdocx/src/paragraph.rs`)**:
   - Add `pub fn add_bookmark_start(&mut self, id: u32, name: &str) -> &mut Self` and `pub fn add_bookmark_end(&mut self, id: u32) -> &mut Self` forwarding to `CT_P` (rejecting empty names or duplicate conflicting IDs cleanly where validated).
   - Add `pub fn add_field_char_begin(&mut self) -> &mut Self`, `pub fn add_field_instr(&mut self, instruction: &str) -> &mut Self`, `pub fn add_field_char_separate(&mut self) -> &mut Self`, `pub fn add_field_char_end(&mut self) -> &mut Self` (or a single `add_complex_field(&mut self, instruction: &str, cached_text: &str)` alongside the low-level `fldChar` run helpers) emitting schema-valid `<w:r><w:fldChar w:fldCharType="..."/></w:r>` and `<w:r><w:instrText xml:space="preserve">...</w:instrText></w:r>`.
3. **Paragraph left border (`crates/rdocx/src/paragraph.rs`)**:
   - Add `border_left`, `border_left_with_space`, `set_border_left` and `set_border_left_with_space` mirroring `border_bottom*` (`crates/rdocx/src/paragraph.rs:1705-1735`), populating `CT_PBdr.left` while preserving existing `top`/`bottom`/`right`/`between`/`bar` edges.
4. **Theming ergonomics (`crates/rdocx/src/document.rs`, `crates/rdocx/src/paragraph.rs`, controlled by `Q-S962-07`)**:
   - Add `Document::set_doc_defaults_font(&mut self, font: &str, size_half_pts: u32)` and `Document::set_doc_defaults_spacing(&mut self, space_after_twips: Option<u32>, line_twips: Option<u32>)` (updating `styles.xml` `<w:docDefaults>`).
   - Add `Paragraph::section_landscape_with_size(mut self, width: Length, height: Length) -> Self` (and `set_section_landscape_with_size`) alongside existing US Letter `section_landscape()` so existing callers stay unchanged.
   - Clarify `add_style` error message to hint `use set_style to replace a built-in style`, and document/confirm hyperlink character style behavior per `Q-S962-07`.
   - Expose matching additive methods in `rdocx-py` and `.pyi` stubs where appropriate.

## Consumer map

| Rule | Entry points and outputs | Shared provider and caller policy | Lifecycle stages compared |
|---|---|---|---|
| Rich headers/footers | `Document::set_header_paragraphs`, `set_first_page_header_paragraphs`, `set_footer_paragraphs`, `set_first_page_footer_paragraphs` | Shared `set_header_footer_part` in `crates/rdocx/src/document.rs:51003` | Author, save, reopen, PDF render |
| Bookmarks & field-char runs | `Paragraph::add_bookmark_start/end`, `add_field_char_*`, `add_field_instr` | `rdocx_oxml::CT_P` child list in `xsd:sequence` order | Author, save, reopen, field update, PDF render |
| Left border | `Paragraph::border_left*` / `set_border_left*` | `CT_PBdr.left` on `CT_PPr`, rendered by `rdocx-layout` | Author, save, reopen, PDF render |
| Theming helpers | `Document::set_doc_defaults_*`, `Paragraph::section_landscape_with_size`, `Document::add_style` error hint | `styles.xml` `docDefaults` and `CT_SectPr` | Author, save, reopen, PDF render |

## Behavior contracts and evidence

| Surface or placement | Exact behavior and boundary examples | Primary source identity and location | Local discriminator or pending evidence |
|---|---|---|---|
| Rich header/footer setters | Passing multi-run or field-bearing `Vec<Paragraph>` writes valid `header*.xml`/`footer*.xml` with `w:hdr`/`w:ftr` root, sets `w:titlePg` on first-page variants, preserves all run formatting/fields on save/reopen and renders in PDF | `crates/rdocx/src/document.rs:51003`, Issue #457 item 8 | Local integration + render test verifying styled runs and `PAGE` fields inside default and first-page headers/footers |
| Bookmark & `fldChar` facade methods | Emits `<w:bookmarkStart w:id="..." w:name="..."/>`, `<w:bookmarkEnd w:id="..."/>`, `<w:r><w:fldChar w:fldCharType="begin|separate|end"/></w:r>` and `<w:r><w:instrText xml:space="preserve">...</w:instrText></w:r>` in exact call order | ECMA-376 `CT_P` / `CT_FldChar`, Issue #457 item 9 | Local integration test building a manual `PAGEREF` TOC entry and round-tripping |
| `Paragraph::border_left*` | Sets `CT_PBdr.left` without clearing `top`/`bottom`/`right`, defaults `space_points` to `4` (or `1` matching `border_bottom`, documented explicitly) | `crates/rdocx/src/paragraph.rs:1705-1735`, Issue #457 item 10 | Local integration + PDF render test verifying left border XML preservation alongside bottom border |
| `set_doc_defaults_*` and `section_landscape_with_size` | Mutates `styles.xml` `<w:docDefaults>` `rPrDefault`/`pPrDefault` in schema order. `section_landscape_with_size(A4)` sets `w:orient="landscape"` with explicit dimensions without changing existing `section_landscape()` | `crates/rdocx/src/paragraph.rs:1833-1844`, Issue #457 theming notes | Local integration test verifying A4 landscape dimensions and updated `docDefaults` on reopen |

## Dependency readiness

- `Depends on`: `none`.
- Lands ahead of `F-X321`. Approval requires answering `Q-S962-07`.

## Acceptance criteria

| ID | Input or setup | Expected observation or refusal | Consumers | Local test | Final gate or pending evidence |
|---|---|---|---|---|---|
| A1 | `set_header_paragraphs` and `set_first_page_footer_paragraphs` with styled multi-run paragraphs | Save/reopen preserves every run/style/field, sets `titlePg` for first-page variant, and PDF renders the rich header/footer | `rdocx`, `rdocx-layout` | `rich_header_and_footer_paragraphs_round_trip_and_render` | Hash harness unchanged |
| A2 | `Paragraph` using `add_bookmark_start/end` and `add_field_char_*` / `add_field_instr` to construct a `PAGEREF` entry | Reopened XML contains exact bookmark IDs/names and `begin`/`instrText`/`separate`/`end` sequence in order | `rdocx` | `paragraph_bookmarks_and_field_char_runs_round_trip_in_order` | Existing field tests green |
| A3 | `Paragraph::border_left` combined with `border_bottom` | Both `w:left` and `w:bottom` exist in `w:pBdr` on reopen and render visibly | `rdocx`, `rdocx-layout` | `paragraph_border_left_preserves_sibling_borders_and_renders` | Hash harness unchanged |
| A4 | `set_doc_defaults_*`, `section_landscape_with_size(A4)`, and `add_style("Heading1")` error message | `docDefaults` and A4 landscape persist across save/reopen. `add_style` error names `set_style` | `rdocx` | `theming_doc_defaults_custom_landscape_and_style_hint_work` | Hash harness unchanged |

## Test matrix

| Case | Modes or state combined | Expected difference or agreement | Wrong implementation rejected |
|---|---|---|---|
| C1 | Default vs first-page rich header/footer, plus plain `set_header(&str)` | First-page sets `titlePg` while default does not. plain `set_header` behavior unchanged | Clobbering `titlePg` or dropping run properties when converting `Paragraph` to `CT_P` |
| C2 | `border_left` alone vs `border_bottom` then `border_left` | Calling `border_left` after `border_bottom` keeps both edges | Overwriting the whole `CT_PBdr` struct instead of mutating `.left` |
| C3 | `section_landscape()` vs `section_landscape_with_size(A4)` | Default `section_landscape()` keeps US Letter (`15840 x 12240`). sized variant writes exact A4 landscape twips | Changing `section_landscape()` default and shifting existing callers/baselines |

## Rejected alternatives

- **Changing `set_header(&str)` signature to take `Vec<Paragraph>`**: rejected because it unnecessarily breaks existing Rust callers when additive `set_header_paragraphs` keeps full backwards compatibility.

## Test plan

**Test gate**: `integration` (from `docs/hld/14-development-backlog.md`).

| Timing | Category | Test | Asserts |
|---|---|---|---|
| local scoped | integration | `rich_header_and_footer_paragraphs_round_trip_and_render` (`crates/rdocx/tests/integration_test.rs`) | Multi-run/field default and first-page headers/footers |
| local scoped | integration | `paragraph_bookmarks_and_field_char_runs_round_trip_in_order` (`crates/rdocx/tests/integration_test.rs`) | Bookmark and `fldChar` run XML order |
| local scoped | integration | `paragraph_border_left_preserves_sibling_borders_and_renders` (`crates/rdocx/tests/integration_test.rs`) | Left border persistence and non-clobbering |
| local scoped | integration | `theming_doc_defaults_custom_landscape_and_style_hint_work` (`crates/rdocx/tests/integration_test.rs`) | `docDefaults`, A4 landscape and `set_style` error hint |
| final sprint | harness | `python3 scripts/hash_harness.py --check` | All 49 entries unchanged |

## HLD impact

- `docs/hld/04-opc-and-packaging.md` (document rich `CT_P`-backed header/footer setters)
- `docs/hld/10-bindings-spec.md` (document new `Paragraph` and `Document` facade methods)

## Risk routing

- **Public API of a published crate** (`docs/hld/10-bindings-spec.md`): additive methods ahead of `F-X321`. verify `cargo publish --dry-run` and SemVer compatibility.
- **Contributed PR or new issue acceptance** (`.claude/commands/design.md`): maps Issue #457 items 8 to 10 and theming notes explicitly.

## Hash harness

Expected to be unchanged across all 49 entries.

## Implementation checklist

- [x] Add rich header/footer paragraph setters (`set_header_paragraphs`, `set_footer_paragraphs`, first-page variants) in `crates/rdocx/src/document.rs`.
- [x] Add `add_bookmark_start/end`, `add_field_char_*`, `add_field_instr` and `border_left*`/`set_border_left*` in `crates/rdocx/src/paragraph.rs`.
- [x] Add `set_doc_defaults_*`, `section_landscape_with_size`, and `add_style` `set_style` hint (plus hyperlink character style behavior per `Q-S962-07`).
- [x] Add integration tests, update HLDs, run `/microscope F-X416 --working` and `/verify --scoped F-X416`.

## Open questions

| ID | Affected F-IDs and A-IDs | Decision and recommendation | Status and answer/source |
|---|---|---|---|
| Q-S962-07 | `F-X416` A4 | Keep `add_hyperlink` existing run styling unchanged by default and add an opt-in `Hyperlink` character-style helper (Recommended so existing hash baselines and callers stay byte-identical) vs automatically attaching `rStyle="Hyperlink"` on every `add_hyperlink` call (which would alter authored hyperlink XML in existing tests and baselines). | Answered 2026-12-11 by user: Recommended (keep `add_hyperlink` default run styling unchanged and add an opt-in `Hyperlink` character-style helper). |
