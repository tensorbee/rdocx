# F-X413a, Reproduce neurotic_docx_bench 2026-12 baseline and fix all 11 conversion failures

**Status**: completed
**Sprint**: S96.2
**Size**: M
**Depends on**: none

## Problem

In `neurotic_docx_bench` edition 2026-12 (Issue #456, `arthrod`), `rdocx-cli` scored `989` of `1,000` DOCX-to-PDF documents, recording `11` conversion failures that score `0` in ITT mean (`48.21` default, `54.48` with `--revision-view tracked`). Reproducing all `1,000` fixtures locally on `sprint/s96.2` (`82495fd3f`) with release `rdocx-cli` produced the exact same `989` of `1,000` outputs and `11` failures, which collapse into four concrete code defects:

1. **6 clean documents** (`clean__07b195a037`, `clean__16e531d5a8`, `clean__1c41ab317c`, `clean__5d848a2e1c`, `clean__97ec0fecd2`, `clean__fca2e2d2fb`) fail with `Word main part requires an exact content-type override` at `crates/rdocx/src/document.rs:27047-27058`. Those valid packages declare `application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml` through `<Default Extension="xml" .../>` in `[Content_Types].xml` rather than `<Override PartName="/word/document.xml" .../>`, while `validated_word_package_class`, `package_class_for_path` (`crates/rdocx/src/document.rs:34935-34939`) and `prepare_staged_package_with_receipts` (`crates/rdocx/src/document.rs:35208-35212`) query only `override_for` instead of `content_type_for`.
2. **3 tracked-change documents** (`tracking_without_comments__c87ab9bf12`, `tracking_without_comments__d996bef4c8`, `tracking_without_comments__e871d6f4c9`) fail with `OXML parsing error: missing required element: insertion element` at `crates/rdocx-oxml/src/revision.rs:2178-2201`. Each document contains `146` to `363` self-closing revision tags (`<w:ins ... />`, `<w:del ... />`) emitted as `Event::Empty`, which `revision_content_bounds` and `ensure_revision_word_prefix_is_mutable` (`crates/rdocx-oxml/src/revision.rs:2203-2213`) fail to match.
3. **1 hybrid Strict OOXML document** (`tracking_without_comments__badc3ff7cc_file_196`) fails with `OXML parsing error: missing required element: settings root` at `crates/rdocx-oxml/src/settings.rs:733-736` because `word/settings.xml`, `word/numbering.xml`, `word/charts/chart1.xml`, `word/theme/theme1.xml` and related parts bind ISO/IEC 29500-1 Strict namespaces (`http://purl.oclc.org/ooxml/wordprocessingml/main`, `http://purl.oclc.org/ooxml/officeDocument/math`, `http://purl.oclc.org/ooxml/officeDocument/relationships`, `http://purl.oclc.org/ooxml/drawingml/*`) rather than Transitional `schemas.openxmlformats.org` URIs.
4. **1 full Strict OOXML document** (`with_comments_tracking__ab85c77154_file_115`) fails with `document has no main document part` at `crates/rdocx/src/document.rs:27013-27017` because `_rels/.rels` and `word/_rels/document.xml.rels` use Strict relationship types (`http://purl.oclc.org/ooxml/officeDocument/relationships/officeDocument`, `styles`, `settings`, `numbering`, `comments`, `header`, `footer`, `footnotes`, `endnotes`, `fontTable`, `theme`, `image`, `chart`, `hyperlink`, `package`) and Strict XML namespaces across all parts.

## Spec reference

- `docs/hld/04-opc-and-packaging.md`, "Relationship types" and "Stored-package validation and damaged-input refusal".
- `docs/hld/08-rendering-spec.md`, "Word revision views".
- `docs/hld/12-testing-strategy.md`, "The Word corpus" and "The Word render fidelity gate".

## Approach

No new crate, module, trait, feature flag or public generic parameter is introduced. All four repairs extend existing concrete helpers in `oxml-opc`, `rdocx-oxml`, `oxml-drawing`, `oxml-chart` and `rdocx`:

1. **Main-part content-type resolution (`crates/rdocx/src/document.rs`)**:
   - In `validated_word_package_class` (`crates/rdocx/src/document.rs:27047-27058`), `package_class_for_path` (`crates/rdocx/src/document.rs:34935-34939`) and `prepare_staged_package_with_receipts` (`crates/rdocx/src/document.rs:35208-35212`), resolve the main part's content type via `package.content_types.content_type_for(&doc_part_name)` (which checks `override_for` first and falls back to extension `Default`).
   - Keep `WordPackageClass::from_content_type(content_type)` strict: generic `application/xml`, missing content types and non-Word content types remain refused with an explicit error.
   - When saving or staging a modified package whose main part had only a `<Default>` entry, ensure the existing staged save path writes an explicit `<Override>` for `&self.doc_part_name` if class conversion or save updates content types, leaving unchanged round-trip parts intact.

2. **Self-closing revision elements (`crates/rdocx-oxml/src/revision.rs`)**:
   - Replace the `(usize, usize)` return of internal helper `revision_content_bounds` with a small internal enum `RevisionBodySpan { Empty { slash_pos: usize, tag_name_end: usize }, Delimited { content_start: usize, content_end: usize } }` (or dedicated helper for read vs rewrite) so:
     - Read callers (`parse_revision_content`, `parse_revision_content_with_facts`) treat `Event::Empty(_)` as empty inner bytes (`0..0`), producing an empty `CT_P` and valid empty `WordFieldInput` slice without failing.
     - `ensure_revision_word_prefix_is_mutable` (`crates/rdocx-oxml/src/revision.rs:2203`) accepts both `Event::Start(root)` and `Event::Empty(root)` and inspects `xmlns:w` identically.
     - Rewrite caller (`refresh_raw_xml` at `crates/rdocx-oxml/src/revision.rs:1363`) preserves `<tag ... />` unchanged when `paragraph_xml` is empty, and expands `<tag ... />` into `<tag ...>{paragraph_xml}</tag>` using the original start tag name when non-empty replacement content is written.

3. **ISO/IEC 29500-1 Strict relationship matching on read (`crates/oxml-opc/src/relationship.rs`, `crates/rdocx/src/document.rs`)**:
   - Add a `pub fn is_same_relationship_type(actual: &str, expected: &str) -> bool` helper in `oxml_opc::relationship::rel_types` (additive public function, SemVer-minor safe ahead of `F-X321`) that matches identical URIs as well as Transitional `http://schemas.openxmlformats.org/officeDocument/2006/relationships/<suffix>` paired with Strict `http://purl.oclc.org/ooxml/officeDocument/relationships/<suffix>` (including `extended-properties` paired with `extendedProperties` and `custom-properties` paired with `customProperties`).
   - Update `Relationships::get_by_type` and `Relationships::get_all_by_type` in `crates/oxml-opc/src/relationship.rs` and direct `rel_types::DOCUMENT` filters in `crates/rdocx/src/document.rs:27013`, `:91557`, `:138064` to match via `rel_types::is_same_relationship_type`, while retaining each imported `Relationship::rel_type` string verbatim on read.

4. **ISO/IEC 29500-1 Strict XML namespace recognition on read (`crates/rdocx-oxml/src/namespace.rs`, `properties.rs`, `settings.rs`, `numbering.rs`, `oxml-core`, `oxml-drawing`, `oxml-chart`)**:
   - Add `pub const STRICT_W_NS`, `pub const STRICT_M_NS`, `pub fn is_word_namespace(ns: &[u8]) -> bool` and `pub fn is_math_namespace(ns: &[u8]) -> bool` in `crates/rdocx-oxml/src/namespace.rs`, plus matching `STRICT_R_NS` / `is_rel_namespace` in `oxml-core::xml` and `STRICT_A_NS` / `STRICT_C_NS` / `STRICT_WP_NS` / `STRICT_PIC_NS` read matchers in `oxml-drawing` and `oxml-chart` where parsers bind namespace URIs.
   - Update `word_prefixes_at` (`crates/rdocx-oxml/src/properties.rs:615`, `crates/rdocx-oxml/src/numbering.rs:732`, `crates/rdocx-oxml/src/settings.rs`) and `is_word_ns` / `is_math_ns` checks on read so Strict URIs bind prefixes identically to Transitional URIs, while serializers continue emitting canonical Transitional prefixes and namespaces on write (`CLAUDE.md`, Domain conventions).

## Consumer map

| Rule | Entry points and outputs | Shared provider and caller policy | Lifecycle stages compared |
|---|---|---|---|
| Main-part content-type fallback | `Document::open`, `Document::from_bytes`, `Document::from_bytes_with_limits`, `Document::package_class`, `Document::save`, `rdocx-cli convert`, Python `Document(...)` | `validated_word_package_class` and `ContentTypes::content_type_for` own resolution. `WordPackageClass::from_content_type` enforces exact Word class membership | Open, class query, PDF render, save and reopen |
| Self-closing revision elements | `CT_Ins`/`CT_Del`/`CT_MoveFrom`/`CT_MoveTo` parse, `parse_revision_content`, `parse_revision_content_with_facts`, `refresh_raw_xml`, `Document::to_pdf_with_options`, `rdocx-cli convert --revision-view tracked` | `revision_content_bounds` and `ensure_revision_word_prefix_is_mutable` in `rdocx-oxml/src/revision.rs` | Open, tracked/accepted/original render, revision mutation, save and reopen |
| Strict OOXML relationship types | `OpcPackage` `.rels` lookup (`Relationships::get_by_type`, `get_all_by_type`), `validated_word_package_class`, header/footer/styles/settings/numbering/comments/notes/image/chart/theme resolution in `rdocx` | `rel_types::is_same_relationship_type` in `oxml-opc` owns Transitional/Strict pairing. Stored `Relationship::rel_type` stays verbatim | Open, part resolution, PDF render, save and reopen |
| Strict OOXML XML namespaces | `rdocx-oxml` (`document`, `settings`, `styles`, `numbering`, `comments`, `header_footer`, `footnotes`, `properties`, `text`), `oxml-drawing`, `oxml-chart`, `rdocx-layout`, `rdocx-cli convert` | `is_word_namespace`, `is_math_namespace`, `is_rel_namespace` and DrawingML/Chart Strict read matchers | Open, style/numbering/settings/comments/chart parse, PDF render, save and reopen |

## Behavior contracts and evidence

| Surface or placement | Exact behavior and boundary examples | Primary source identity and location | Local discriminator or pending evidence |
|---|---|---|---|
| Main-part content-type lookup | `<Override PartName="/word/document.xml" ContentType="..."/>` wins over `<Default>`. When no `<Override>` exists, `<Default Extension="xml" ContentType="...document.main+xml"/>` resolves to `WordPackageClass::Document`. `<Default Extension="xml" ContentType="application/xml"/>` or missing entry still returns `Err` | ECMA-376 Part 2 section 10.1.2.2 (`ContentTypes` Override then Default fallback) and `neurotic_docx_bench` 6 clean docs (`5d848a2e1c`, etc.) | Local RED/GREEN test comparing valid Word `<Default>`, generic `application/xml` `<Default>` refusal, and `<Override>` precedence |
| Empty self-closing revision element (`<w:ins .../>`, `<w:del .../>`) | Parses as valid empty revision (zero runs/paragraphs) in accepted, original and tracked views. Mutating it expands to `<w:ins ...>...</w:ins>`. Malformed non-XML still returns `Err` | ISO/IEC 29500-1 `CT_RunTrackChange` allows zero children (`minOccurs="0"`) and `neurotic_docx_bench` 3 tracked docs (`c87ab9bf12`, `d996bef4c8`, `e871d6f4c9`) | Local RED/GREEN test covering self-closing `<w:ins/>` and `<w:del/>` parse, tracked PDF render, edit/refresh and save/reopen |
| Strict OOXML relationships (`http://purl.oclc.org/ooxml/officeDocument/relationships/*`) | Matched identically to Transitional equivalents by `get_by_type`, `get_all_by_type` and `validated_word_package_class`. Unrelated custom URIs and wrong-suffix URIs never match. Multiple `officeDocument` relationships (e.g. one Transitional plus one Strict) are still refused as ambiguous | ISO/IEC 29500-1 Annex A/B Strict relationship URIs and `neurotic_docx_bench` `ab85c77154_file_115.docx` | Local RED/GREEN test with Strict `_rels/.rels` + `word/_rels/document.xml.rels`, plus dual-`officeDocument` refusal control |
| Strict OOXML XML parts (`http://purl.oclc.org/ooxml/*`) | `word/document.xml`, `settings.xml`, `styles.xml`, `numbering.xml`, `comments.xml`, `header*.xml`, `footer*.xml`, `footnotes.xml`, `endnotes.xml`, `theme1.xml`, `chart1.xml` parse under Strict namespaces. Unknown/wrong namespaces (e.g. `urn:other`) remain refused on root checks | ISO/IEC 29500-1 Strict namespace URIs and `neurotic_docx_bench` `badc3ff7cc_file_196.docx` and `ab85c77154_file_115.docx` | Local RED/GREEN tests for hybrid Strict (`file_196` shape) and full Strict (`file_115` shape) open, text/settings/styles/comments extraction and PDF render |

## Dependency readiness

- `Depends on`: `none`.
- All target crates (`oxml-core`, `oxml-opc`, `oxml-drawing`, `oxml-chart`, `rdocx-oxml`, `rdocx`) are ready on `sprint/s96.2` (`82495fd3f`).
- Approval requires answering `Q-S962-01` and `Q-S962-02` below.

## Acceptance criteria

| ID | Input or setup | Expected observation or refusal | Consumers | Local test | Final gate or pending evidence |
|---|---|---|---|---|---|
| A1 | Valid `.docx` whose `[Content_Types].xml` declares `<Default Extension="xml" ContentType="...wordprocessingml.document.main+xml"/>` with no `<Override>` for `/word/document.xml` | `Document::open`, `Document::from_bytes`, `package_class()` (`WordPackageClass::Document`), PDF render and save/reopen succeed. Same package with `<Default Extension="xml" ContentType="application/xml"/>` still fails with unsupported content-type error | `rdocx`, `rdocx-cli` | `main_part_default_xml_content_type_opens_and_rejects_generic_xml` | All 6 clean failing `convert_1000` fixtures produce valid PDFs |
| A2 | `.docx` containing self-closing `<w:ins ... />` and `<w:del ... />` inside paragraphs alongside populated `<w:ins>...</w:ins>` | Open succeeds, `story_revisions` sees both empty and populated revisions, tracked and accepted PDF render succeed, and rewriting an empty revision expands cleanly to `<w:ins ...>...</w:ins>` | `rdocx-oxml`, `rdocx`, `rdocx-cli` | `self_closing_revision_elements_parse_render_and_expand_on_mutation` | All 3 tracked failing `convert_1000` fixtures produce valid PDFs |
| A3 | Hybrid Strict `.docx` (Transitional `.rels`, Strict `settings.xml` and `numbering.xml` under `http://purl.oclc.org/ooxml/wordprocessingml/main`) | Open, settings/numbering read and PDF render succeed. Root element in bogus namespace `urn:other` still returns `MissingElement("settings root")` | `rdocx-oxml`, `rdocx`, `rdocx-cli` | `hybrid_strict_ooxml_settings_and_numbering_parse_while_foreign_root_fails` | `tracking_without_comments__badc3ff7cc_file_196.docx` produces valid PDF |
| A4 | Full Strict `.docx` (Strict `_rels/.rels`, Strict `word/_rels/document.xml.rels`, Strict `document.xml`, `styles.xml`, `settings.xml`, `comments.xml`, `header1.xml`, `footer1.xml`, `theme1.xml`, `chart1.xml`) | Open, paragraph/comment/header/footer/style extraction and PDF render succeed. Duplicate Transitional + Strict `officeDocument` rels are refused | `oxml-opc`, `oxml-drawing`, `oxml-chart`, `rdocx-oxml`, `rdocx`, `rdocx-cli` | `full_strict_ooxml_package_opens_renders_and_rejects_duplicate_main_rels` | `with_comments_tracking__ab85c77154_file_115.docx` produces valid PDF |
| A5 | Full `neurotic_docx_bench` 2026-12 `convert_1000` run with release `rdocx-cli convert --to pdf --revision-view tracked` | `1,000` of `1,000` PDFs produced (`0` failures), post-S96.1 + `F-X413a` baseline score recorded, temporary PDF outputs removed after scoring (disk hygiene) | `rdocx-cli` | Local synthetic regressions A1 to A4 | Local `convert_1000` run (`1000/1000` generated and scored) recorded in sprint evidence |

## Test matrix

| Case | Modes or state combined | Expected difference or agreement | Wrong implementation rejected |
|---|---|---|---|
| C1 | Main-part content type via `<Override>` vs valid Word `<Default>` vs generic `application/xml` `<Default>` vs missing `<Default>` | `<Override>` and valid Word `<Default>` open and report identical `WordPackageClass`. generic `application/xml` and missing fail | Blindly accepting any XML part without checking `WordPackageClass::from_content_type` |
| C2 | Self-closing `<w:ins/>` and `<w:del/>` with zero children vs populated `<w:ins><w:r>...</w:r></w:ins>`, across Accepted, Original and Tracked views plus mutation/reopen | Empty revisions produce no phantom text in any view, survive save/reopen, and expand cleanly when mutated | Returning `(0, 0)` blindly into `refresh_raw_xml` (which would prepend replacement bytes before `<w:ins .../>` and corrupt XML) |
| C3 | Strict OOXML `settings.xml` + `numbering.xml` vs foreign `xmlns:w="urn:bogus"` root | Strict URI parses settings/numbering identically to Transitional. `urn:bogus` still errors with `MissingElement("settings root")` | Dropping namespace validation altogether instead of accepting exactly Transitional and ISO/IEC 29500-1 Strict URIs |
| C4 | Full Strict package (`_rels/.rels` + part `.rels` + `document`/`styles`/`comments`/`header`/`footer`/`theme`/`chart`) vs package with both a Transitional and Strict `officeDocument` rel | Full Strict opens and renders body, header, footer, comment and styled text. dual `officeDocument` rels are rejected as multiple main relationships | Matching only `rel_types::DOCUMENT` without updating `Relationships::get_by_type`, which would open the main part but silently drop styles, headers, footers, comments and images |

## Rejected alternatives

- **Pre-normalizing Strict OOXML bytes by string-replacing `http://purl.oclc.org/ooxml/` with `http://schemas.openxmlformats.org/`**: rejected because naive byte replacement corrupts literal document text, custom XML payloads and unmodelled subtree preservation (`CLAUDE.md`: preserve unmodelled XML verbatim).
- **Allowing any main part without validating its resolved content type**: rejected because damaged-input refusal tests require rejecting non-Word main parts and generic `application/xml` declarations.

## Test plan

**Test gate**: `regression` (from `docs/hld/14-development-backlog.md`).

| Timing | Category | Test | Asserts |
|---|---|---|---|
| local scoped | regression | `main_part_default_xml_content_type_opens_and_rejects_generic_xml` (`crates/rdocx/tests/regression_test.rs`) | Old-source RED on valid Word `<Default>`, fixed-source GREEN plus refusal on `application/xml` |
| local scoped | regression | `self_closing_revision_elements_parse_render_and_expand_on_mutation` (`crates/rdocx/tests/regression_test.rs`) | Old-source RED (`missing required element: insertion element`), fixed-source GREEN across render and mutation |
| local scoped | regression | `hybrid_strict_ooxml_settings_and_numbering_parse_while_foreign_root_fails` (`crates/rdocx/tests/regression_test.rs`) | Old-source RED (`missing required element: settings root`), fixed-source GREEN plus foreign-NS refusal |
| local scoped | regression | `full_strict_ooxml_package_opens_renders_and_rejects_duplicate_main_rels` (`crates/rdocx/tests/regression_test.rs`) | Old-source RED (`document has no main document part`), fixed-source GREEN across parts and render |
| local scoped | unit | `strict_relationship_type_matching_covers_ooxml_strict_uris` (`crates/oxml-opc/src/relationship.rs`) | Transitional/Strict pairing, `extendedProperties`/`customProperties` casing, non-match refusal |
| final sprint | oracle | `neurotic_docx_bench` `convert_1000` (`rdocx-cli convert --to pdf --revision-view tracked`, `1000/1000` scored) | `0` conversion failures and recorded post-fix ITT mean, median, Jaccard, SSIM and text-boundary baseline |

## HLD impact

- `docs/hld/04-opc-and-packaging.md` (document Strict OOXML relationship-type matching and main-part `<Default>` content-type fallback)
- `docs/hld/12-testing-strategy.md` (record `neurotic_docx_bench` 2026-12 `convert_1000` baseline reproduction and `1000/1000` conversion gate)

## Risk routing

- **Any parser or serialiser** (`docs/hld/04-opc-and-packaging.md`): preserve `xsd:sequence` order and unmodelled XML verbatim on read/write. verify prefix-tolerant/Strict read with fixed Transitional write.
- **Public API of a published crate** (`docs/hld/10-bindings-spec.md`): additive `rel_types::is_same_relationship_type` in `oxml-opc` and `STRICT_W_NS`/`STRICT_M_NS` in `rdocx-oxml` are SemVer-minor compatible ahead of `F-X321`. verify `cargo publish --workspace --dry-run` and `.crate` sizes at final sprint gate.
- **An external oracle comparison** (`.claude/skills/differential-testing.md`): pin `neurotic_docx_bench` edition `2026-12` (`bench_version=1.2.0`, SHA-256 verified Hugging Face `arthrod/neurotic_docx_bench-fixtures` `convert_1000.csv`).
- **Contributed PR or new issue acceptance** (`.claude/commands/design.md`): maps Issue #456's 11 conversion failures to A1 to A5 without dropping any failing document.

## Hash harness

Expected to be unchanged across all 49 entries. All changes affect only previously failing inputs (`<Default>` main-part content type, empty self-closing revisions, and Strict OOXML namespaces/relationships).

## Implementation checklist

- [x] Add `rel_types::is_same_relationship_type` and update `Relationships::get_by_type` / `get_all_by_type` in `crates/oxml-opc/src/relationship.rs` plus unit tests.
- [x] Update `validated_word_package_class`, `package_class_for_path`, `prepare_staged_package_with_receipts` and `rel_types::DOCUMENT` filters in `crates/rdocx/src/document.rs`.
- [x] Fix `revision_content_bounds`, `ensure_revision_word_prefix_is_mutable` and `refresh_raw_xml` in `crates/rdocx-oxml/src/revision.rs` for `Event::Empty` self-closing revision tags.
- [x] Add Strict OOXML read namespace helpers in `oxml-core`, `rdocx-oxml`, `oxml-drawing` and `oxml-chart` and wire them into read-side namespace checks (`word_prefixes_at`, `settings`, `numbering`, `styles`, `document`, `comments`, `theme`, `chart`).
- [x] Add all four RED/GREEN regressions to `crates/rdocx/tests/regression_test.rs`.
- [x] Verify all 11 previously failing `convert_1000` fixtures convert cleanly (`1000/1000`), record the post-`F-X413a` baseline, and delete temporary generated PDFs.
- [x] Update `docs/hld/04-opc-and-packaging.md` and `docs/hld/12-testing-strategy.md`.
- [x] Run `/microscope F-X413a --working` (including `hygiene` disk check) and `/verify --scoped F-X413a`.

## Open questions

| ID | Affected F-IDs and A-IDs | Decision and recommendation | Status and answer/source |
|---|---|---|---|
| Q-S962-01 | `F-X413a` A3, A4 | Recognize ISO/IEC 29500-1 Strict OOXML namespaces (`http://purl.oclc.org/ooxml/*`) and Strict relationship types on read across `oxml-opc`, `rdocx-oxml`, `oxml-drawing`, `oxml-chart` and `rdocx`, while keeping serializers canonical Transitional on write (Recommended) vs refusing edits on Strict packages and allowing read/render only. | Answered 2026-12-11 by user: Recommended (recognize Strict OOXML namespaces and relationship types on read across `oxml-opc`, `rdocx-oxml`, `oxml-drawing`, `oxml-chart` and `rdocx` while keeping write canonical Transitional). |
| Q-S962-02 | `F-X413a` A1 | Allow `validated_word_package_class` and `Document` open/save checks to resolve `/word/document.xml` via `ContentTypes::content_type_for` (`Override` then `Default`) while still requiring an exact `WordPackageClass` match and refusing generic `application/xml` (Recommended) vs requiring an explicit `<Override>` on open. | Answered 2026-12-11 by user: Recommended (resolve via `content_type_for` while still requiring an exact `WordPackageClass` match and rejecting generic `application/xml`). |
