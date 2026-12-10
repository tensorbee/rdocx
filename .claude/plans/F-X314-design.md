# F-X314, Preserve tab, line feed and carriage return in Word part attribute values

**Status**: completed
**Sprint**: S96.1
**Size**: L
**Depends on**: F-X312
**Test gate**: regression

Approved by the claude INT on 2026-11-12 after design contract passes 1 (`.claude/reviews/F-X314-design-contract-pass-1.md`, 6 defects, 4 smells, 4 nitpicks), 2 (`-pass-2.md`, 3 defects, 0 smells, 3 nitpicks) and 3 (`-pass-3.md`, 0 defects, 0 smells, 2 nitpicks, both applied here). Revision 5 (sha256 6f259491) is pinned at 3a81fd2e. The tolerant reader fallback follows the INT decision recorded for pass 1 D1. F-X312, its provider, is done at 197309af.

Draft revision 5 of 2026-11-12, written as a `/design F-X314 --draft` pass. The user routed the defect under Q-S961-INT-15, registered at 972180c0. Revision 2 applied the user's answers of 2026-11-12, relayed by the claude INT, who renumbered revision 1's proposed questions:
- **Q-S961-INT-22** was revision 1's Q-S961-INT-20. The answer is to include: F-X314 repairs the raw-byte readers, including the ampersand double escape, and then applies the whitespace rule to their attributes.
- **Q-S961-INT-23** merges revision 1's Q-S961-INT-21 and Q-S961-INT-22. The answer folds in `docProps/custom.xml` property names and the preserved attribute writers on regenerated elements.

The registration at canonical 506f907b records both and resizes the story to L (`docs/hld/14-development-backlog.md:9383-9393`, `docs/sprints/BACKLOG.md:896`, `docs/sprints/CURRENT_SPRINT.md:54`). Revision 1 is kept as `/private/tmp/s961-f314-design-1/F-X314-design.rev1.md` (sha256 0fda70f4).

Revision 3 recorded the user's answers of 2026-11-12, relayed by the claude INT, to revision 2's two new questions. Q-S961-INT-24 includes the theme `a:latin/@typeface` reader. Q-S961-INT-25 accepts both newly reachable refusals (option A). Revision 3 also applied the F-X312 re-pin list once F-X312 was integrated at 9232dd83 and recorded done at 197309af. Revision 2 is kept as `F-X314-design.rev2.md` (sha256 ab627cd9).

Revision 4 answers design contract pass 1 (`.claude/reviews/F-X314-design-contract-pass-1.md`: 6 defects, 4 smells, 4 nitpicks) by finding ID. It applies the INT decision on D1 of 2026-11-12. That decision keeps the raw text of a value the reader cannot decode and adds no open-time refusal, because the user accepted only the two refusals of Q-S961-INT-25. It also follows the documented `table.rs:633-637` tolerance. Revision 3 is kept as `F-X314-design.rev3.md` (sha256 61507b1b).

Revision 5 answers design contract pass 2 (`.claude/reviews/F-X314-design-contract-pass-2.md`: 3 defects, 0 smells, 3 nitpicks), which closed every pass 1 finding except a D1 remainder. The fixes are:
- P2-D1: both readers check UTF-8 first, so non-UTF-8 keeps today's error class and message.
- P2-D2: A5's shared control uses a reference-only theme.
- P2-D3: a fallback leg holds a literal tab.
- P2-N1 to P2-N3 are corrected in place.

Source facts stay pinned at 3a81fd2e, which is still the canonical HEAD. Revision 4 is kept as `/private/tmp/s961-f314-design-1/F-X314-design.rev4.md` (sha256 566cf6e1). The status stays `draft`.

Source facts are pinned to canonical `sprint/s96.1` at 3a81fd2e, which claims F-X315 for parallel work. F-X313 is integrated at c1bb5288 and recorded done at 56655c9a. The product pin follows from these diffs:
- `git diff --stat 9dddb9f1 3a81fd2e -- crates Cargo.lock Cargo.toml` touches `crates/rdocx/src/document.rs`, `crates/rdocx/src/html.rs`, `crates/rdocx-py/src/paragraph.rs` and `crates/rdocx-py/tests/test_core.py`, all from F-X313.
- In `rdocx` `document.rs` the product hunks are `@@ -42984,15 +42984,23`, `@@ -43186,7 +43194,7`, `@@ -45330,28 +45338,28` and `@@ -45368,10 +45376,10`, plus tests from `@@ -77749`. Lines after the first hunk therefore move by 8. Every `rdocx` `document.rs` citation at or after line 43000 is re-pinned below, for example the watermark `w:rFonts` escape now at `:43570`. Earlier lines hold.
- `html.rs` changed at `:3318` and later. The citation `:3122-3300` holds. `rdocx-py` `paragraph.rs` changed at `:611`, so `:1151` is now `:1165`, and `:315-372` holds.
- `rdocx-oxml`, `oxml-core`, `rdocx-layout`, `oxml-layout`, `rdocx` `field.rs`, `odt.rs`, `epub.rs`, `comparison.rs`, `content_control.rs`, `bibliography.rs`, `redaction.rs` and `building_block.rs` are unchanged since 506f907b, so their citations hold.

**Predecessor wheel.** It is F-X313's fixed wheel: sha256 be586de6, `/private/tmp/s961-f313-impl-1/wheels-fixed`, installed in `/private/tmp/s961-f313-impl-1/venv-fixed`. The wheel and the venv `_rdocx.abi3.so` share sha256 44c4e47e. Its `RUNS.json` `wheel_builds.fixed.source_at_build` records key-file sha256 values, and they equal `git show 3a81fd2e:<path>` for every product file F-X313 changed: `crates/rdocx/src/document.rs` 69fbd530, `crates/rdocx/src/html.rs` 09909231, `crates/rdocx-py/src/paragraph.rs` b3a5cf8b and `Cargo.lock` 6628a538. F-X313's worker branch started at 9dddb9f1, which already held F-X312's product change. So the wheel's product source equals 3a81fd2e.

Every earlier probe was rerun on this wheel. `logs/*-x313fixed-be586de6.*` are byte-identical (`cmp`) to the logs taken on the F-X311 wheel 3344584e and the F-X312 fixed2 wheel a54c0b05: attribute inventory, reader classes, raw-reader consumers, exports, raw readers and the Q-S961-INT-25 refusals. Neither F-X312 nor F-X313 changes a Word attribute reader or writer, so the earlier logs stay valid. Probes ran read-only with `python -I -B`. Scripts and logs are under `/private/tmp/s961-f314-design-1`:
- `scripts/run_attribute_inventory.py` writes `logs/attribute-inventory-predecessor.json` and `.summary.txt`. It drives 50 public Python calls that author `pq<TAB>A<LF>B<CR>C` and records the call result, the literal attribute bytes in every XML part, the expat read, and the public getter live and after a reread.
- `scripts/run_reader_classes.py` writes `logs/reader-classes-predecessor.json`. It opens packages whose attributes hold `pq&#9;NN&amp;Z` or a literal `pq<TAB>NN&amp;Z`, saves them unchanged, then regenerates by part and by owning element.
- `scripts/run_raw_reader_consumers.py` writes `logs/raw-reader-consumers-predecessor.json`. It covers style names, style references and run fonts holding `R&D`, `a<b>c`, `q"u'o` and whitespace, plus font matching and opened references.
- `scripts/probe_exports.py` writes `logs/exports-predecessor.txt`: the HTML, Markdown, ODT, RTF, EPUB and PDF consumers of style and font names.
- `scripts/probe_raw_readers.py` writes `logs/raw-readers-predecessor.txt`, the first double-escape evidence.
- `scripts/probe_int25_refusals.py` writes `logs/int25-refusals-fixed2-a54c0b05.txt`: the Q-S961-INT-25 refusal classes, messages and atomicity.
- `scripts/probe_d1_fallback.py` writes `logs/d1-fallback-x313fixed-be586de6.txt`, new in revision 4. It covers `a&nbsp;b` and `a&b` in a style name and a run font, an unknown entity in a `w:jc` token, the ODT leading-space and non-XML cases, and a fragment whose style id holds a literal tab.
- `scripts/probe_p2d3_tab_fallback.py` writes `logs/p2d3-tab-fallback-x313fixed-be586de6.txt`, new in revision 5. A style name and a run font holding `a&b<TAB>c` read `a&b\tc` raw today. They regenerate as `a&amp;b<TAB>c`, reread as `a&amp;b\tc`, and grow to `a&amp;amp;b<TAB>c`. A run `w:rFonts w:ascii="F\xffX"` refuses the open with `XmlError` "OXML parsing error: UTF-8 error: invalid utf-8 sequence of 1 bytes from index 1".
- `scripts/probe_epub_edge.py` writes `logs/epub-edge-x313fixed-be586de6.txt`, new in revision 4: the EPUB refusal for a style id holding U+0001.
- `scripts/scan_samples_all_parts.py` writes `logs/samples-scan-all-parts.txt`, new in revision 4. It scans every XML and rels part of every hashed sample. `scripts/scan_samples.py` and `logs/samples-scan.txt` are the revision 2 scan of the hashed parts only.
- `scripts/python_docx_attribute_oracle.py` writes `logs/python-docx-attribute-oracle.json`: python-docx 1.2.0 on lxml 6.1.3.
- `scripts/attribute_sites.py` writes `logs/attribute-sites-43d1ab5f.tsv`, the 577 non-test attribute write sites. Product source in those crates is unchanged at 3a81fd2e apart from the shifted `rdocx` `document.rs` lines.
- `logs/tuple-free-string-sites-506f907b.tsv` classifies the 176 `rdocx-oxml` quick-xml tuple pushes as 71 constants, 17 namespace declarations and 88 free strings. Revision 4 reclassifies `settings.rs:3044` (`w:uri`) from namespace to free string (D6), giving 89 free-string sites.

A read-only source survey of every consumer of the raw values supplied the consumer table. The sites that drive the design were rechecked at 3a81fd2e: `field.rs:6696-6722`, `:7128-7176`, `:14197-14221`, `:6905-6914`, `odt.rs:460-470`, `:1839-1849`, `:2037-2050`, `:2116-2123`, `epub.rs:2157-2164`, `document.rs:45741-45748`, `:49402-49410`, `numbering.rs:774-794`, `rdocx-oxml/src/theme.rs:211-220`, `:284-285`, `:306-330`, `settings.rs:3028-3048`, `glossary.rs:1330-1360`, `:1612-1615`, `:1968-1990`, `custom_properties.rs:144-160`, `:382-394`.

## Problem

Two defects share one root: rdocx does not treat a Word attribute value as XML character data on both sides of the round trip.

**Whitespace.** A public string holding a tab, line feed or carriage return that rdocx stores in a Word part attribute is written literally. XML 1.0 attribute value normalization (section 3.3.3) reads each literal one back as a space. The probe proves it on 38 of 50 public calls (Inventory).

Take `Document.add_comment(.., author="pq\tA\nB\rC")`. The call returns, and the live `Comment.author` is exact. `word/comments.xml` holds the literal characters, so expat and `Document.from_bytes(..).comments[0].author` both read `pq A B C`. Opened documents lose the same way. An attribute holding `&#9;` reads exactly and survives an unchanged save. As soon as an edit regenerates its element, the value is written literally and rereads as a space.

**Raw readers.** Font names, style names, style ids, style links and style references are read as raw attribute bytes, with no reference decoding. Take `Document.add_style("R&D", ..)`:
- The save writes `w:name w:val="R&amp;D"`.
- A reread reports `Style.name == "R&amp;D"`.
- After the reopen, `paragraph.style = "R&D"` raises `KeyError: no style with ID or name 'R&D'`.
- The next regeneration writes `R&amp;amp;D`, and every further save adds another `amp;`.

The same holds for `<`, `>`, `"` and `'`, and for every run, style and numbering `w:rFonts` name (`logs/raw-reader-consumers-predecessor.json`).

Consumers inherit the raw value:
- **ODT.** After a reread, the export writes `fo:font-family="F&amp;amp;G"` where the fresh document writes `F&amp;G` (`logs/exports-predecessor.txt`).
- **RTF.** After a reread, the font table entry is `H&amp;I` where the fresh document writes `H&I` (same log).
- **Layout.** Fonts are matched by the raw name. So `w:ascii="Courier&#32;New"` falls back to Carlito, while a literal `Courier New` resolves to Liberation Mono (`font_matching`).
- **Comparisons.** About ten facade paths compare a raw id or font name with a value read through a decoding path, so they disagree today (Consumers).

Root causes, from source at 3a81fd2e:

**Writers.** Every regenerated attribute escapes only the five markup characters.
- The quick-xml 0.41.0 tuple `push_attribute((&str, &str))` applies `escape` (`src/escape.rs:115-117`).
- `FieldXmlStart::push`, `push_word` and `push_planned_word` (`crates/rdocx-oxml/src/text.rs:5611-5636`, `:5712-5741`, `:5558-5584`) measure with `escaped_source_len` and emit through that tuple. So do `write_word_attributes` and `write_word_value` (`:5962-6010`, `:6065-6090`).
- `FieldSourcePiece::Escaped` recipes and root-merge attributes use the same five-character selector, `escaped_source_piece` (`:5174-5186`).
- The facade splices in `rdocx` and the `oxml-core` custom property writer escape the same five characters or fewer.

**Readers.**
- `run_properties.rs:1090-1101` reads every `w:rFonts` attribute with `std::str::from_utf8(&attr.value)`.
- `properties.rs:506-517` `get_word_val_attr` does the same for every `w:val` it serves. That includes `w:pStyle` (`paragraph_properties.rs:986`), `w:rStyle` (`run_properties.rs:1078`) and `w:tblStyle` (`table.rs:1064`).
- `styles.rs:265-271` reads `w:styleId`, `w:type` and `w:default` raw.
- `styles.rs:2402-2415` `get_val_attr` and `get_word_attr` read the style scalars raw: `w:name`, `w:basedOn`, `w:next`, `w:link`, `w:aliases`, the toggles and `w:uiPriority` (`apply_style_scalar`, `:2027-2030`).
- `rdocx-oxml/src/theme.rs:211-220` `get_attr` reads `a:latin/@typeface` raw (`:188`) for the public `rdocx_oxml::theme::Theme::from_xml`. That path has no production caller (D5): layout takes its theme from `oxml_drawing::theme::CT_OfficeStyleSheet::from_xml` (`rdocx` `document.rs:54144-54148`), which already decodes `typeface` (`oxml-drawing/src/theme.rs:929-939`, `:1362-1369`), and projects it through `Theme::from(&CT_OfficeStyleSheet)` (`rdocx-oxml/src/theme.rs:284-285`).
- `table.rs:638-646` compensates for one caller pair with `unescaped_word_val_attr`, which unescapes `w:tblCaption` and `w:tblDescription` without normalizing. When unescaping fails, it keeps the raw text (`table.rs:633-637`).

The raw readers tolerate malformed references: a style name or run font holding `a&nbsp;b` or `a&b` opens and reads its raw text (`logs/d1-fallback-x313fixed-be586de6.txt`). The R1 comment reader refuses the same bytes for the whole document. The repair keeps that tolerance (Approach, The reader repair).

## Inventory

"Raw" is the literal attribute value in the saved part. "Expat" is what Python's stdlib expat, a conforming reader, reads from those bytes. "Live" and "reread" use the public getter where one exists. The whitespace sample is `pq<TAB>A<LF>B<CR>C`, and "spaced" means `pq A B C`.

### Writers reached by public Python and Native routes

| Route | Attribute and part | Writer at 3a81fd2e | Outcome at 3a81fd2e |
|---|---|---|---|
| `Paragraph.add_hyperlink(.., tooltip=)`, `add_internal_hyperlink(.., tooltip=)`, `Document.add_heading_hyperlink(.., tooltip=)` | `w:hyperlink/@w:tooltip`, document | `text.rs:29914-29916` `push_word`, reserved at `:19995-19997` | Raw literal, expat spaced. No tooltip getter |
| `Document.add_comment(author=, initials=)`, `add_comment_on_text`, `reply_to` | `w:comment/@w:author`, `@w:initials`, comments | `comments.rs:492-500` tuple | Raw literal, expat spaced. Live exact, reread spaced |
| `Document.insert_content_control(tag=, alias=)` | `w:tag/@w:val`, `w:alias/@w:val` | `content_control.rs:3946-3959` `write_val_element`, then the staged reread | Live and reread already spaced |
| `Document.set_content_control_tag`, `set_content_control_alias` | same | `rdocx` `content_control.rs:2934-2940` through `xml_attr` | Raw literal, live and reread spaced |
| `Document.set_content_control_type(.., drop_down_list or combo_box)` | `w:listItem/@w:displayText`, `@w:value` | `rdocx` `content_control.rs:3410-3418`, `:5478-5487` through `xml_attr` | Raw literal, expat spaced |
| `Run.add_legacy_form_field(text_input(name=, default=, format=, help_text=, status_text=))`, `drop_down_list([choice])` | `w:ffData` children `@w:val` | `text.rs:24794-24806`, `:24808-24823` | Raw literal, expat spaced. `LegacyFormField.name`, `.default_value`, `.choices` exact (unescape-only reader) |
| `Document.add_story_permission_range(editor=, group=)` | `w:permStart/@w:ed`, `@w:edGrp` | `text.rs:28591-28599` tuple | Raw literal, expat spaced |
| `Document.add_picture(.., options=PictureOptions(name=, description=, title=))` | `wp:docPr/@name`, `@descr`, `@title` | `drawing.rs:262-269` `FieldXmlStart::push` | `Picture.name`, `.description`, `.title` spaced live and reread |
| `Run.add_field(instruction)` | `w:fldSimple/@w:instr` | `FieldSourcePiece::Escaped` recipes | Raw literal, expat spaced |
| `Document.compare(edited, author, timestamp)` | `w:ins/@w:author`, `w:del/@w:author` | `rdocx` `comparison.rs:859-875` | `Revision.author` spaced live and reread |
| `Document.add_numbering_definition([ListLevel(text=)])` | `w:lvlText/@w:val`, numbering | `numbering.rs:3726-3730` tuple | Raw literal, expat spaced |
| `Document.set_text_watermark(text)` | `v:textpath/@string` | `header_footer.rs:159-160` tuple | Raw literal, expat spaced |
| `Document.add_custom_xml_store(item, schema_uris=)` | `ds:schemaRef/@ds:uri`, `customXml/itemProps1.xml` | `rdocx` `bibliography.rs:1866-1888` `xml_attribute` | Raw literal, expat spaced |
| `Font.name`, `.name_east_asia`, `.name_complex_script`, `Document.default_font_name`, `add_style(.., font_name=)`, `ListLevel(font=)`, `SectionHandle.set_text_watermark(font_family=)` | `w:rFonts` attributes in document, styles, numbering, header | `text.rs:5962-6010` `write_word_attributes` (from `run_properties.rs:1669-1720`), `rdocx` `document.rs:43570` | Raw literal, expat spaced. `Font.name` exact only because the reader is raw. `R&D` rereads `R&amp;D` |
| `Document.add_style(name, style_id=)`, `set_style(.., based_on=, next_style=)` | `w:style/@w:styleId`, `w:name`, `w:basedOn`, `w:next`, `w:link` | `styles.rs:551`, `:2541-2564` `write_style_string`, `:2457-2512` `write_rewritten_style_scalar` | Raw literal. `Style.name` exact for whitespace, `R&amp;D` for `R&D`, then `R&amp;amp;D` |
| `Run.style_id`, `Paragraph.style`, `Table.style` (existing styles) | `w:rStyle`, `w:pStyle`, `w:tblStyle` `@w:val` | `FieldXmlStart::push_word` (`run_properties.rs:1661`, `paragraph_properties.rs:1484`, `table.rs:1237`) | A raw id rereads as written, matching the raw `w:styleId`. An escaped id rereads escaped |
| `Document.embed_font(name, ..)` | `w:font/@w:name`, `w:altName/@w:val`, fontTable | `font_table.rs:686`, `:767` through the forwarding `push_attribute_escaped` (`:830-832`) | `embed_font` refuses C0 controls (`document.rs:49402-49410`), so only `&` and other markup reach it. Reader decodes and normalizes (`font_table.rs:889-905`) |
| `Document.custom_properties[name] = ..` | `property/@name`, `docProps/custom.xml` | `oxml-core` `custom_properties.rs:382-394` tuple | Live exact, reread spaced |
| Native only: `Document::set_document_variable(name, value)` (`rdocx` `document.rs:48134`), read by `document_variable(name)` (`:48129`) | `w:docVar/@w:name`, `@w:val`, settings | `settings.rs:3028-3036` tuple. The values are not validated (`settings.rs:1577-1600`) | Raw literal. The reader is R1 (`settings.rs:3611-3619`, `:3670-3684`), so a tab rereads as a space |
| Native only: `Document::set_compatibility_setting(name, uri, value)` (`document.rs:48173`), read by `compatibility_settings()` (`:48165`) | `w:compatSetting/@w:name`, `@w:uri`, `@w:val`, settings | `settings.rs:3039-3048` tuple. `w:uri` is a free attribute value, not a namespace declaration, so revision 4 counts it among the free-string sites | Raw literal, R1 reread spaced |
| Native only: `Document::create_building_block(BuildingBlock { name, category, description, gallery, .. })` and `update_building_block` (`building_block.rs:474`, `:537`), read by `building_blocks()` (`:330`) | glossary `w:docPartPr` children `@w:val` | `glossary.rs:1340`, `:1355` lexical splices and `:1612-1615` `write_value_bytes`, each through quick-xml `escape`, plus the facade tuples `building_block.rs:830`, `:863` | Raw literal, expat spaced. The reader is R2 (`glossary.rs:1968-1990`), so rdocx rereads a literal tab exactly |

### Routes that refuse first, unchanged

Each of these refuses before any change and keeps that behaviour:
- `add_bookmark` and `add_internal_hyperlink(.., bookmark)`: bookmark name
- comment `date=`: RFC 3339
- `ContentControlTypePayload.date(format)`
- `set_content_control_binding`: xpath and prefix mappings
- `Font.language`: language tag
- the `compare` timestamp (`comparison.rs:1144`)
- `embed_font` names with control characters
- style lookup by an unknown name (`KeyError`)

### Readers

| Class | Readers | Evidence | Change here |
|---|---|---|---|
| R1, decode and normalize | `w:tooltip`, `w:anchor`, `w:docLocation` (`text.rs:29562-29583`), comments (`comments.rs:435-450`), `w:tag`, `w:alias` (`content_control.rs:3961-3985`), `w:listItem` (`content_control.rs:540-570`), `wp:docPr`, `w:lvlText`, numbering `w:pStyle` (`numbering.rs:774-794`), `w:permStart` (`rdocx` `comments.rs:191`), font table (`font_table.rs:889-905`), custom properties (`custom_properties.rs:338-350`), settings `w:docVar` and `w:compatSetting` (`settings.rs:3611-3619`, `:3670-3684`), the production theme (`oxml-drawing/src/theme.rs:929-939`), and in `rdocx` `document.rs:25661-25690`, `:56331-56357`, `:21839-21857`, `field.rs:12938-12975`, `:9546-9597` | A literal source tab regenerates as a space. `&#9;` regenerates as a literal tab | None |
| R2, unescape only | legacy `w:ffData` values (`text.rs:13591-13627`), `w:fldSimple/@w:instr` (`text.rs:31082-31106`), glossary `w:val` (`glossary.rs:1968-1990`, refuses a malformed reference), `w:tblCaption` and `w:tblDescription` (`table.rs:638-646`, keeps raw text on failure), `rdocx` `field.rs:14197-14221` `resolved_element_attribute` (44 callers in `field.rs`, refuses a malformed reference) | A literal tab reads as a tab. `&#9;` reads as a tab | Legacy, `w:instr`, glossary and `resolved_element_attribute`: none. Table caption and description become R1 through the repaired `get_word_val_attr`, keeping their raw-text fallback. The two style and numbering closure sites in `field.rs` (`:6696-6722`, `:7128-7176`) stop calling `resolved_element_attribute` and read R1 (D2) |
| R3, raw bytes | `w:rFonts` (`run_properties.rs:1090-1101`). `get_word_val_attr` and its 40 callers (`properties.rs:506-517`). Style `w:styleId`, `w:type`, `w:default` (`styles.rs:265-271`). Style scalars through `get_val_attr` and `get_word_attr` (`styles.rs:2402-2415`, with `preserved_style_attribute` at `:2436-2450`). The legacy public `Theme::from_xml` `a:latin/@typeface` (`theme.rs:188`, `:211-220`), with no production caller | `&#9;` regenerates as `&amp;#9;`. `R&D` rereads `R&amp;D`. `Courier&#32;New` falls back to Carlito | Repaired to R1, with the raw-text fallback |

`run_properties.rs:2904` and `numbering.rs:1156` are attribute allow-lists, not readers. Numbering level `w:rPr` goes through the same `CT_RPr` reader (`numbering.rs:1540`). No raw reader of these attributes exists in `rdocx-layout`, `rdocx-html`, `rdocx-pdf`, `oxml-layout`, `rdocx-py` or `rdocx-wasm`. They consume the model.

### Consumers of the R3 values

"Today" is the behaviour for a value whose raw bytes hold `&`, which is any value written with `<`, `>`, `"`, `'` or `&`, or any reference. "After" is the behaviour with the repaired readers. A value whose raw bytes hold no `&` and no literal tab, LF or CR decodes to itself, so every consumer is unchanged for it.

| Consumer | Value | Today | After | A-ID |
|---|---|---|---|---|
| Getters: `rdocx` `style.rs:23-49` (`Style::style_id`, `name`, `based_on`, `linked_style`, `next_style`), `paragraph.rs:2965`, `run.rs:1468`, `table.rs:3079` (`style_id`), `run.rs:1383` `font_name`, `run.rs:88-91`, `document.rs:44857` `default_font_name`. Python `rdocx-py` `document.rs:13259-13266`, `formatting.rs:267-293`, `:575-610`, `:927`, `paragraph.rs:1165`, `table.rs:772` | ids, names, fonts | The escaped spelling, `R&amp;D` | `R&D` | A6, A13 |
| Lookup and mutation: `document.rs:46350` `style`, `:46465` `set_default_style`, `:46495-46539` `remove_style`, numbering links `:46100`, `:46242`, `style.rs:1057` `get_by_id`. Python `find_style` and `style_id_of_type` (`rdocx-py` `paragraph.rs:315-372`, `table.rs:34-53`), header and footer style by name (`document.rs:2367-2372`) | user `R&D` against the stored id or name | Misses. Python raises `KeyError`. A user-set `R&D` sits beside a raw `R&amp;D` | Found, consistent | A6, A13 |
| Style graph, inheritance and projection: `style.rs:820-1081`, `rdocx-layout/src/style_resolver.rs:480-735`, `:1183`, `rdocx-layout/src/table.rs:565-574`, `:1057-1144`, `engine.rs:7047`, `:11676`, `:12245`, `:12771`, `:17189`, `rdocx-html/src/emitter.rs:119-128`, `markdown.rs:28-45`, `:152-160`, `:236-254`, `:705-711`, `epub.rs:871`, `:1758`, `:1914-1960`, `odt.rs:1108`, `:1192`, `:1607`, `:2005`, `template.rs:1391`, `html.rs:3122-3300`, `field.rs:6629-6950`, `document.rs:25250-25656`, `:50286-50499` | id against id, name against a literal | Consistent, because both sides come from the same reader | Consistent. Diagnostics that embed an id show the decoded form. ASCII literal checks such as `Heading`, `toc N`, `Hyperlink` and `HTML Code` now match a name spelled with references, such as `toc&#32;1` | A9 control |
| Numbering cross-checks: `document.rs:45745`, `:45799`, `:45869-45911`, `:46149`, `:46165`, `:46520`, `:46526`, `:46922` | raw `style_id` against decoded `lvl.p_style` | False "references missing style" and "not reciprocally linked" errors. `remove_style` misses numbering references. `numbering_level_for_style` misses, so the effective numbering level is wrong | Consistent | A9 RED |
| `remove_style` reference scan, `xml_references_style` (`document.rs:25661-25690`, decodes), called at `:46787` on raw header, footer, note, comment and glossary parts | raw id against decoded references | Can delete a style still used in a header or footer. The call at `:46745` runs on `to_xml` output and cancels out | Consistent | A9 RED |
| Hyperlink unwrap, `document.rs:21839-21857` (decodes `w:rStyle`), against raw `hyperlink_character_style_ids` (`:39100-39113`) | id | A Hyperlink style whose id holds `&` is not cleared | Cleared | A9 |
| Fragment insert and rich mail merge dependency closure: `field.rs:6617`, `word_value_attributes` (`:6696-6722`), today through `resolved_element_attribute` (unescape only), against raw `style.style_id` (`:6629`, `:6646`, `:6676`) | id, `w:numId` | Prunes styles that are used | Kept. `word_value_attributes` reads R1 through the new private `word_value_text` (D2), so an id holding literal whitespace also agrees with the repaired model | A9 RED, M14 |
| Style rename edits: `word_value_edits` (`field.rs:7133-7176`, R1 through `word_value_text` after D2), keys `format!("{}Merge{n}", style.style_id)` (`:6910-6912`), used by `patch_word_value[s]` (`:7111`, `:7119`, `:6971`, `:7002`) | id | Keys miss, so referencing `w:pStyle`, `w:rStyle`, `w:tblStyle` and `w:link` are not renamed | Keys match. `:7173` splices `new.as_bytes()` unescaped, which **would write malformed XML for an id with `&`**. The replacement goes through `escape_word_attribute` (Approach) | A9 RED, M13 |
| TOC: custom `\t` styles (`field.rs:11971-11980`), entry recognition (`:12576`, raw `entry_style_ids` `:13345-13361` against decoded `w:pStyle` `:12955-12975`), retarget (`:13079`) | id, name | `\t "R&D,1"` does not match. Existing entries are not recognised. Needless retarget | Consistent | A9 |
| STYLEREF: `rdocx-layout/src/engine.rs:9448-9493`, `rdocx` `field.rs:16820-16832`, `:17529-17530`, raw aliases against the decoded instruction | id, name | `STYLEREF "R&D"` finds nothing | Found | A9 RED |
| Font resolution: `rdocx-layout/src/engine.rs:16352-16441` `word_font_for_slot` and `resolve_font_family`, then `oxml-layout/src/font.rs:2783-2872` (`FontKey`, caller families, embedded aliases, fontdb `Family::Name`, `map_font_name`) | `w:rFonts`. Theme fonts reach layout through the decoding `oxml-drawing` path and are not affected | The escaped spelling is the lookup key. `Courier&#32;New` falls back to Carlito | Decoded key. `Courier New` resolves to Liberation Mono | A7 RED |
| Embedded fonts: `oxml-layout/src/font.rs:1637`, `:2840`, aliases built from fontTable names (decoded, `rdocx` `document.rs:54451` `extract_embedded_fonts`) | `w:rFonts` against `w:font/@w:name` | A font embedded as `R&D` is never matched by a run using it | Matched | A7 RED |
| ODT: `odt.rs:2116-2123` `text_style_xml` re-escapes the selected run font with `escape_xml` (`:2298`) | `w:rFonts` | Writes `fo:font-family="R&amp;amp;D"` | Writes `R&amp;D` | A8 RED |
| ODT: `validate_font_family_projection` (`odt.rs:2037-2050`, called at `:466-468`) | `w:rFonts` | A raw `&#9;` or `&apos;X&apos;` passes and exports a wrong name | A decoded name holding a tab, LF or CR, a leading or trailing space, or wrapping quotes is refused with "ODT cannot preserve font family". A decoded non-XML character is refused earlier by `validate_xml_value` (`odt.rs:466`, `:1839-1849`) with "invalid XML character". Each matches a fresh document holding the same name | A16, Q-S961-INT-25 |
| RTF: `rtf.rs:913` `write_font_table`, through `run_font` (`:1366`) | `w:rFonts` | Writes the text `R&amp;D` | Writes `R&D` | A8 RED |
| HTML and EPUB: `rdocx-html/src/css.rs:120`, `sanitize.rs:57-73` (drops names holding `'`, `"`, `;`, braces, parentheses, `<`, `>`, `&`, `\`, `/` or a control character), `emitter.rs:292`, `:391`, `epub.rs:133`, `:2431` | `w:rFonts` | Any name spelled with a reference holds `&` and is dropped | `&`, `<`, `>` and quotes are still dropped. A reference to a safe character, such as `&#233;`, is now emitted decoded | A8 control |
| PDF: `oxml-pdf/src/writer.rs:737`, `:2356` `sanitize_font_name`, used only when a face has no family (`oxml-layout/src/font.rs:2999-3008`) | requested name | `RampD` | `RD` | none, fallback only |
| EPUB style id check, `epub.rs:1569` `ensure_xml_value` (`:2157-2164`) | id | Raw text passes | A decoded non-XML character is refused with "EPUB export error: style identifier contains a character forbidden by XML 1.0", as for a fresh id holding U+0001 (`logs/epub-edge-x313fixed-be586de6.txt`). This is the non-XML character class Q-S961-INT-25 accepted | A16 |
| CLI inspect, `rdocx-cli/src/commands.rs:81-155`, `:558-613` | id, font | `R&amp;D` | `R&D` | Covered by the model getters |
| Writers re-serialising model values: `styles.rs:551`, `:2527`, `:2561`, `run_properties.rs:1661`, `:1669-1720`, `paragraph_properties.rs:1484`, `table.rs:1237`, and in `rdocx` `content_control.rs:6036-6074` | all | `&amp;amp;` on every regeneration, except where `write_style_string` replays raw bytes (`:2551-2555`) | Written once | A3, A6, A11 |

Facade readers that parse these attributes from raw XML already decode: `document.rs:25661-25690`, `:56331-56357`, `:21839-21857`, `field.rs:12938-12975`, `:9546-9597` and `rdocx-cli/src/commands.rs:2597-2678`. `field.rs:14197-14221` only unescapes. After D2 it no longer serves the style closure. `building_block.rs:704-706` and `content_control.rs:6036-6074` do not read the value.

### Opened documents and preservation

| State | Outcome at 3a81fd2e |
|---|---|
| Any opened package saved without edits | Every XML part byte-identical, references and hex references included |
| `w:ffData` values, `w:permStart`, `wp:docPr`, `w:fldSimple`, `w:listItem` holding `&#9;`, then a body paragraph append, or `add_run` on every body paragraph | Source spans kept. These elements are regenerated only when they themselves are rebuilt |
| `w:tooltip`, `w:tag`, `w:alias` holding `&#9;`, `&#x9;` or `&#10;`, then a body paragraph append | Regenerated literal, reread spaced. **Silent loss** |
| comment attributes, `w:lvlText` or `custom.xml` property names holding `&#9;`, then an edit of their part | Regenerated literal, reread spaced. **Silent loss** |
| an unknown attribute `x:keep="pq&#9;A.."` on `w:p`, then a body paragraph append | `pq A B C` after the staged reread. **Silent loss** |
| a style `w:name` of `R&#38;D` | `Style.name == "R&#38;D"`, lookup of `R&D` raises `KeyError`, and an unchanged save keeps `styles.xml` byte for byte |
| style `w:name`, `w:rFonts` or `w:rStyle` holding `&#9;` or `&amp;`, then a regenerating edit | `&amp;#9;` or `&amp;amp;`, growing on every save |
| style `w:name` or run `w:rFonts` holding the malformed `a&nbsp;b` or `a&b` | Opens and reads the raw text, and an unchanged save keeps the bytes. A regeneration writes `a&amp;nbsp;b` or `a&amp;b`, which rereads `a&amp;nbsp;b` or `a&amp;b` and grows to `a&amp;amp;nbsp;b` on the next regeneration |
| `w:jc w:val="&nbsp;"`, a token read through `get_word_val_attr` | Opens. `alignment` is `None` |

### Writer site families

`logs/attribute-sites-43d1ab5f.tsv` lists 577 non-test write sites. Each is in one of these families:
- **Constants and tokens.** Literals, `ST_*` names, numbers, booleans and allocated ids. Whitespace cannot reach them, and their bytes cannot change.
- **Namespace declaration values** (`xmlns`, `xmlns:*`). Excluded, with the reason in Approach, The writer rule.
- **`FieldXmlStart` attribute methods** (`push`, `push_word`, `push_planned_word`) and the generic Word attribute emitters `write_word_attributes` and `write_word_value`. These cover 285 call sites in `rdocx-oxml`, changed centrally.
- **Field and root recipes.** `FieldSourcePiece::Escaped` (`text.rs:28181-28185`) and root-merge `Decoded` attributes (`text.rs:1036-1062`, `:1229`, `:1498-1510`), changed centrally.
- **Free-string quick-xml tuple pushes in `rdocx-oxml`**: 89 sites, the 88 listed in `logs/tuple-free-string-sites-506f907b.tsv` plus `settings.rs:3044` (`w:uri`), which revision 4 reclassifies (D6). Each switches to one helper. The settings sites `:3032`, `:3033`, `:3043`, `:3044` and `:3045` carry `w:docVar` and `w:compatSetting`. They include these preserved-attribute writers:
  - `comments.rs:546`
  - `comments_extended.rs:172`, `:296`
  - `content_control.rs:359`, `:388`, `:876`, `:911`, `:2778`, `:2795`
  - `document.rs:14655`
  - `font_table.rs:826-832`
  - `header_footer.rs:389`
  - `numbering.rs:380`, `:1004`, `:1271`, `:1976`, `:2146`, `:4724` (`push_extra_attributes` at `:1002-1006`)
  - `styles.rs:2173`, `:2474`, `:2481`, `:2510`
  - `text.rs:1590`, `:1601`
- **`rdocx-oxml` glossary lexical splices**: `glossary.rs:1340`, `:1355` and `:1612-1615`. Each switches from quick-xml `escape` to `append_escaped_attribute`. These are the building block metadata writers (D6).
- **`rdocx` facade splices that produce Word part attribute values:**
  - the local escapers: `content_control.rs` `xml_attr` (`:2238-2243`), `bibliography.rs` `xml_attribute` (`:1883-1888`) and `redaction.rs` `escape_attribute_value` (`:1169-1185`). `field.rs` `xml_escape_attribute` (`:12450-12452`) is removed and its callers call `escape_word_attribute` (S4)
  - the inline quick-xml escapes: `bibliography.rs:2386-2389`, `comparison.rs:859-875`, `document.rs:21763` (`r:id`), `document.rs:43570` (watermark `w:rFonts`), and the attribute branch at `field.rs:14797-14803`
  - the decoded tuple pushes: `comparison.rs:3438`, `:6676`, `:13883`, `document.rs:2971`, `:4989`, `:5020`, `building_block.rs:830`, `:863`
  - the unescaped style rename splice at `field.rs:7173`
- **`oxml-core` custom properties**: `custom_properties.rs:384-389` (`fmtid`, `pid`, `name`). `:156` writes `self.extra_namespaces`, which `extra_namespace_declarations` fills with `xmlns:*` keys only (`custom_properties.rs:54`, `oxml-core/src/xml.rs:469-485`). It is a namespace declaration writer, so it is excluded and unchanged (D4).
- **Out of scope:**
  - Element text escapes: `text.rs:6134-6160` `write_text`, `document.rs:8248-8270` `produce_imported_xml`, and the `rdocx` text splices such as `comparison.rs:13642`, `:14002`, `:21241`, `field.rs:12446`, `:14769`, `content_control.rs:6405` and `template.rs:2260`.
  - Non-Word outputs: the ODT, EPUB, SVG, MathML and HTML writers. Their only change is the decoded input above.
  - Raw source byte copies: `push_raw`, `push_raw_word`, `Attribute` pushes, `placeholder.rs:4851`, `:4880`, `flat_opc.rs:588`, `comparison.rs:6998`, `:8376`, `:8568`, `:11104` and `:13992`.
  - Writers that already escape whitespace: F-X290 `push_merge_attribute` (`field.rs:23343-23358`), the F-X312 relationship writer and the signature canonical writer.

### Compatibility fact

python-docx 1.2.0 on lxml 6.1.3 (`logs/python-docx-attribute-oracle.json`) writes `w:tooltip` and comment `w:author` as `a&#9;b`, `a&#10;b`, `a&#13;b` and `a&#13;&#10;b`. It keeps `a b` literal and rereads each exactly. lxml decodes every attribute on read, so python-docx reads a style name stored as `R&amp;D` as `R&D`. The decimal spelling is the one F-X312 chose, and it matches the existing workspace precedent (`rdocx` `field.rs:23351-23353`, `rpptx-oxml` `namespace.rs:306-310`, `presentation.rs:228-231`).

## Spec reference

- `docs/hld/04-opc-and-packaging.md`, lines 147 to 158, "No read or save admits a literal character XML 1.0 cannot carry", which admits tab, LF and CR.
- `docs/hld/04-opc-and-packaging.md`, lines 603 to 608. F-X312 extends this relationship serialization paragraph with the decimal reference rule this story mirrors.
- `docs/hld/08-rendering-spec.md`, "Native Office font consumption" (line 3428), for the decoded font names layout now matches.
- `docs/hld/10-bindings-spec.md`, lines 1808 to 1837 at 3a81fd2e, the Python story links paragraph that F-X312 (ending `:1831`) and F-X313 (`:1832-1837`) extend.
- `docs/hld/14-development-backlog.md`, F-X314, lines 9383 to 9393 at 3a81fd2e.
- W3C XML 1.0 Fifth Edition, section 3.3.3 Attribute-Value Normalization, section 2.11 End-of-Line Handling, and section 4.1 Well-formedness constraint Legal Character.

## Approach

### Contract

This follows the registration and Q-S961-INT-13, Q-S961-INT-22 and Q-S961-INT-23:
- Every attribute value that rdocx regenerates from a decoded string writes a tab as `&#9;`, a line feed as `&#10;` and a carriage return as `&#13;`, so a CRLF becomes `&#13;&#10;`. A space stays a literal space.
- `&`, `<`, `>`, `'` and `"` keep the exact bytes each writer writes today.
- Every reader in scope decodes references and applies XML 1.0 attribute value normalization, the R1 rule. A value it cannot decode keeps its raw text, as today.
- An unchanged part or untouched element keeps its source bytes.
- No public item is added.
- No authoring route gains or loses a refusal, and no open gains one. Refusals that already apply to fresh documents become reachable from opened documents through decoding: the ODT font family and non-XML character refusals, the save refusal for a non-XML character, and the EPUB style id refusal. All of them are in the classes Q-S961-INT-25 accepted, and A16 states each one.

### The reader repair

One crate-private function in `crates/rdocx-oxml/src/properties.rs`, beside `get_word_val_attr`, which every repaired reader already imports or sits next to:

```rust
/// Reads one attribute value as XML character data: references decoded and
/// attribute value normalization applied. A value quick-xml cannot decode,
/// such as `&nbsp;`, a bare `&` or `&#0;`, keeps its raw text, as these
/// readers did before, so every document that opened before still opens.
pub(crate) fn attribute_text(attribute: &Attribute<'_>, decoder: Decoder) -> Result<String> {
    let raw = std::str::from_utf8(&attribute.value)?;
    match attribute.decoded_and_normalized_value(XmlVersion::Implicit1_0, decoder) {
        Ok(value) => Ok(value.into_owned()),
        Err(quick_xml::Error::Escape(_)) => Ok(raw.to_owned()),
        Err(error) => Err(error.into()),
    }
}
```

The fallback is exact:
- It triggers on `quick_xml::Error::Escape` only, which covers `UnrecognizedEntity`, `UnterminatedEntity`, `InvalidCharRef` and `TooManyNestedEntities` (`quick-xml-0.41.0/src/escape.rs:44-60`).
- The result is the attribute's raw bytes as UTF-8, unchanged, with no normalization: byte for byte what `from_utf8(&attr.value)` returns today. A literal tab, LF or CR in such a value stays literal, so `a&b<TAB>c` reads `a&b\tc` (P2-D3).
- `std::str::from_utf8` runs first, with `?` through the existing `From<Utf8Error>` conversion. A non-UTF-8 value therefore fails with today's `OxmlError::Utf8`, whose message is "UTF-8 error: invalid utf-8 sequence of 1 bytes from index 1" for `F\xffX`. Python shows it as `XmlError` "OXML parsing error: UTF-8 error: ..." (`oxml-core/src/error.rs:7-8`, `:25-26`, `logs/p2d3-tab-fallback-x313fixed-be586de6.txt`). Decoding first would instead raise `quick_xml::Error::Encoding`, which becomes `OxmlError::Xml` with "XML error: cannot decode input using UTF-8" (`quick-xml-0.41.0/src/encoding.rs:56`, `:123-131`). The order prevents that (P2-D1).
- After `from_utf8` succeeds, the decode step cannot fail with `quick_xml::Error::Encoding`, because the workspace enables no `encoding` feature (`Cargo.toml:92`) and `Decoder::decode` is the same `from_utf8`. The last arm stays only for exhaustiveness, so in practice a value either decodes or takes the `Escape` fallback.

Repaired readers:
1. `run_properties.rs:1093`, the `w:rFonts` loop, for all its attributes.
2. `properties.rs:506-517` `get_word_val_attr`, for all 40 callers. A token that decodes cleanly is unchanged unless its raw bytes hold `&` or a literal tab, LF or CR. A token with a malformed reference keeps its raw text, so a parse that degrades today, such as `w:jc w:val="&nbsp;"` reading `alignment` `None`, degrades the same way. Error text is unchanged.
3. `styles.rs:265-271`, the `w:styleId`, `w:type` and `w:default` reads, and `styles.rs:2407-2415` `get_word_attr`, which `get_val_attr` and `preserved_style_attribute` call. `write_style_string` (`:2541-2564`) compares the model value with `preserved_style_attribute` to decide whether to keep raw bytes. Both sides now go through `attribute_text`, so an unchanged scalar still keeps its source bytes. Both reads change in the same commit.
4. `table.rs:638-646` `unescaped_word_val_attr` becomes a plain call to the repaired `get_word_val_attr`. Unescaping again would decode twice, so a source caption `a&amp;amp;b` would read `a&b` instead of `a&amp;b` (mutant M8). The documented tolerance "a malformed entity is kept verbatim" (`table.rs:633-637`) is kept by the same fallback.
5. `theme.rs:188`, the `a:latin/@typeface` read of the public `Theme::from_xml`, reads through `attribute_text(..).ok()`. That keeps today's swallowing of a non-UTF-8 value as `None` (`theme.rs:211-220`), and a malformed reference keeps its raw text. `get_attr` keeps serving the colour attributes unchanged, and `apply_tint_shade` is untouched (CLAUDE.md, "Things that are deliberately wrong"). This path has no production caller (D5). Q-S961-INT-24 includes it so the legacy projection agrees with the production `oxml-drawing` path. The existing control `shared_theme_adapter_matches_the_legacy_theme_projection` (`theme.rs:312`) proves that agreement.

The two `rdocx` `field.rs` closure sites read R1 without changing `resolved_element_attribute` (D2). `word_value_attributes` (`:6696-6722`) and `word_value_edits` (`:7128-7176`) are the fragment and rich mail merge readers of `w:val` on `w:numId`, `w:pStyle`, `w:rStyle`, `w:tblStyle`, `w:link` and the numbering style links. They are the only readers of those attributes in `field.rs` that compare against model values. Both switch to one new private function beside them:

```rust
/// The Word `w:val` of a dependency element, read as the model reads it.
fn word_value_text(element: &BytesStart<'_>, resolver: &NamespaceResolver) -> Result<Option<(Vec<u8>, String)>>
```

It resolves the attribute exactly as `resolved_element_attribute(.., b"val", AttributeNamespace::Word)` does. It then checks UTF-8 first, mapping a failure to today's `Error::Other(format!("invalid XML attribute value: {error}"))` (`:14212-14213`) (P2-D1), and only then reads with `decoded_and_normalized_value`. On `quick_xml::Error::Escape(error)` it returns `Error::Other(format!("invalid XML attribute entity: {error}"))`, the same class and prefix `resolved_element_attribute` returns today (`:14214-14216`). The inner `EscapeError` text can differ for values that are not one well-formed reference (P2-N1). `quick_xml::escape::unescape` stops at the next `&` or `;` (`escape.rs:276-303`), while attribute normalization searches for `;` only (`escape.rs:766-807`). So for `a&b&c;` today's message names an unterminated entity, and the new one names the unrecognized entity `b&c`. Both refuse, and A9's `x&nbsp;y` gives identical text on both paths (range `2..6`). Fragment insert and rich mail merge therefore keep refusing a malformed reference, with the same class and prefix, and no route gains or loses a refusal. For every decodable value the two sites read what the repaired model reads. The other 42 `resolved_element_attribute` callers (bookmark names and anchors, `w:instr`, `w:fldCharType`, relationship ids, `w14:paraId`, comment authors and the rest) are unchanged. `w:instr` therefore stays R2 in both the model (`text.rs:31082-31106`) and the facade, so no attribute is read two ways. `rdocx` cannot call the `rdocx-oxml` `pub(crate)` function. The registration excludes new public API. `word_value_text` has two callers today. So the rule's second copy sits next to its only users.

**Why the fallback cannot double-escape.** Let v be the model string. Every writer writes E(v), the attribute selector's output. E(v) is always well formed, because every `&` it writes begins `&amp;`, `&lt;`, `&gt;`, `&apos;`, `&quot;` or a decimal reference. The reader therefore decodes E(v) successfully, and since decoding inverts E for every string, it reads exactly v. The fallback can only apply to source bytes rdocx did not write. So:
- An unchanged save keeps the source, for example `a&nbsp;b`, byte for byte.
- The first regeneration writes the escaped raw text once, `a&amp;nbsp;b` or `a&amp;b`. That is the writer rule applied to the model string `a&nbsp;b` or `a&b`.
- Every later reread decodes it back to `a&nbsp;b` or `a&b`, and every later regeneration writes the same bytes.

Each value reaches a fixed point after one write. Today the same value grows by one `amp;` on every save (`logs/d1-fallback-x313fixed-be586de6.txt`). The fallback keeps the raw text the user saw before. It does not guess what Word would render for `&nbsp;`.

A decoded value can hold a character XML 1.0 forbids only when the source holds an illegal character reference such as `&#1;`. quick-xml 0.41.0 rejects only `&#0;` (`src/escape.rs:2349-2360`), which now takes the raw fallback. Package reads do not run `validate_strict_xml_1_0` (`oxml-core/src/xml.rs:55`) on Word body or styles parts. R1 attributes already decode such a reference today, and a regenerating save then refuses with the HLD 04 error. The repair extends that behaviour to the R3 attributes, which Q-S961-INT-25 accepted.

### The writer rule in `rdocx-oxml`

One selector in `crates/rdocx-oxml/src/text.rs`, beside `escaped_source_piece` (`:5174-5186`), which stays the element text selector:

```rust
// Attribute values. The pinned quick-xml selector plus tab, line feed and
// carriage return as decimal references, because attribute value
// normalization on read turns each literal one into a space. F-X312 writes
// relationship values the same way. Namespace declaration values keep the
// text selector, see `push_attribute_value`.
fn escaped_attribute_piece(byte: u8) -> Option<&'static [u8]> {
    match byte {
        b'\t' => Some(b"&#9;"),
        b'\n' => Some(b"&#10;"),
        b'\r' => Some(b"&#13;"),
        _ => escaped_source_piece(byte),
    }
}
fn escaped_attribute_len(value: &str) -> Result<usize>
pub(crate) fn append_escaped_attribute(output: &mut Vec<u8>, value: &str)
/// Pushes one attribute through the attribute selector, or through the text
/// selector for `xmlns` and `xmlns:*`.
pub(crate) fn push_attribute_value(start: &mut BytesStart<'_>, name: &str, value: &str)
```

`push_attribute_value` pushes `(name.as_bytes(), escaped.as_bytes())`. That is quick-xml's raw tuple, which copies bytes unchanged (`src/events/attributes.rs:416-435`). The new crate-visible items in `rdocx-oxml` are `push_attribute_value` and `append_escaped_attribute` in `text.rs`, the second for the `glossary.rs` splices, and `attribute_text` in `properties.rs` (P2-N3). `escaped_attribute_piece` and `escaped_attribute_len` stay private to `text.rs`. `push_attribute_value` replaces the forwarding wrapper `font_table.rs:830-832`, which this removes.

Each user changes measurement and emission together:
- `FieldXmlStart::push`, `push_word` and `push_planned_word` (`:5558-5584`, `:5611-5636`, `:5712-5741`). Reservation uses `escaped_attribute_len`, emission goes through `push_attribute_value`, and the `#[cfg(test)]` materialization counts stay. `push_planned_namespace` keeps the text selector. `push_raw`, `push_raw_word` and `push_raw_attribute` copy source bytes and do not change.
- `write_word_attributes` (`:5985-6002`) and `write_word_value` (`:6079-6086`).
- The hyperlink collapsed reservation (`:19985-20009`), for `r:id`, `w:anchor`, `w:tooltip`, `w:docLocation` and extras.
- The `FieldSourcePiece::Escaped` consumers at `:5445`, `:5870`, `:5894`, `:24031`, `:27820`, `:27833`, `:28211` and `:28234`. Every producer is an attribute value: `w:instr`, legacy `w:val` patches, and `rewritten_field_element_pieces` at `:27216`.
- Root-merge `Decoded` attributes: measurement at `:1045` and `:1498`, emission at `:1059-1061`, `:1229` and `:1508-1510`. The namespace pairs keep the text selector: `:1187`, `:1412`, `:1422`, `:30290`, `:30476`, `:30552-30555`, `:30826`, `:30851`, `:30981` and `:30994`.
- The 89 free-string tuple pushes, including `settings.rs:3044` `w:uri` (D6). The 71 constant pushes may switch for uniformity, which changes no byte.
- The glossary splices `glossary.rs:1340`, `:1355` and `:1612-1615`, which use `append_escaped_attribute` (D6).

Namespace declaration values are excluded for three reasons. The resolver facts compare the exact escaped spelling they read (`text.rs:1184-1186`). A URI reference holds no whitespace (RFC 3986 section 2). No public route authors one.

### The facade rule in `rdocx`

`rdocx` cannot call a `pub(crate)` item of `rdocx-oxml`, and the registration excludes new public API. So `crates/rdocx/src/lib.rs` gets one crate-private function with the F-X312 body. It is named `escape_word_attribute`, which avoids a clash with the existing private `redaction.rs` `escape_attribute_value(value, quote)` (N1):

```rust
pub(crate) fn escape_word_attribute(value: &str) -> String {
    quick_xml::escape::escape(value)
        .replace('\t', "&#9;")
        .replace('\n', "&#10;")
        .replace('\r', "&#13;")
}
```

Every facade site that uses quick-xml `escape` or the tuple for a Word part attribute value calls it:
- `bibliography.rs:2386`, `:2389`
- `comparison.rs:860-861`, `:873-874`, `:3438`, `:6676`, `:13883`
- `document.rs:2971`, `:4989`, `:5020`, `:21763`, `:43570`
- `building_block.rs:830`, `:863`
- every caller of `field.rs` `xml_escape_attribute` (`:12450-12452`), at `:8742`, `:10067`, `:10700`, `:12094`, `:12297`, `:12328`, `:12371`, `:12471`, `:12493`, `:12767`, `:13210`, `:27532`, `:29490`, `:29680` and `:30150`. They call `escape_word_attribute` directly, and the forwarder `xml_escape_attribute` is removed, as the `font_table.rs` forwarder is (S4). The callers that pass a namespace URI (`:8742`, `:10067`, `:10700`, `:12767`, `:27532`, `:29490`, `:30150`) change no byte, because a URI holds no tab, LF or CR.
  - `:23905` is the test fixture helper `issue289_simple` inside `mod tests` (`field.rs:23764-27324`), not a facade site (P2-N2). It calls `escape_word_attribute` only because the forwarder is gone.
  - `:29680-29683` already chains `.replace('\r', "&#13;").replace('\n', "&#10;").replace('\t', "&#9;")` after the forwarder. This plan edits that site, so the edit drops the three now-redundant replacements and leaves only `escape_word_attribute(&replacement)`. The bytes are unchanged, because each character maps to the same reference in either order (P2-N2).
- `field.rs:14797-14803`
- `field.rs:7173`, where the unescaped rename replacement becomes `escape_word_attribute(new)`

Three local escapers write different bytes for `>` and `'`, and they keep those bytes. Each gains only the three whitespace replacements, after its existing ones:
- `content_control.rs` `xml_attr` (`:2238-2243`)
- `bibliography.rs` `xml_attribute` (`:1883-1888`)
- `redaction.rs` `escape_attribute_value` (`:1169-1185`), a per-character match that gains three match arms

### The `oxml-core` rule

`crates/oxml-core/src/custom_properties.rs` gains one private function `escape_property_attribute` with the same body, used at `:384-389` only. `:156` writes namespace declarations and keeps the tuple (D4). The module is `pub mod custom_properties` (`oxml-core/src/lib.rs:5`), but a private `fn` in it is not public API. **No new `oxml-core` item is public**, so the public-item question the INT raised does not arise. `CustomProperties::to_xml` is public and changes its output for names holding these characters. rpptx shares the type (`crates/rpptx/src/lib.rs:31`, Python `Presentation.custom_properties`, `rpptx.pyi:400`), so its output changes the same way.

### Byte stability across mixed writers

For each writer E, the new output is E(v) followed by the three replacements, or the same per-character selector with three more arms:
- E never writes a tab, LF or CR in place of another character.
- Each replacement output starts with `&`. The replacements run after E, so E has already escaped any `&` in the input and never sees the new ones.
- So for a value without tab, LF or CR, the new output equals E(v) byte for byte. For a value with them, only those bytes change.
- `escaped_source_piece` is pinned to quick-xml 0.41.0 `escape`: `&amp;`, `&lt;`, `&gt;`, `&apos;`, `&quot;` (`text.rs:5174-5176`, `src/escape.rs:115-117`). Moving a tuple push or a `FieldXmlStart` emission onto `escaped_attribute_piece` keeps every other byte.
- `xml_attr` and `xml_attribute` leave `>` and `'` literal and keep doing so. `redaction.rs` honours the quote character and keeps doing so.
- The `field.rs:7173` splice gains markup escaping, which is not only whitespace. It is reachable only once the repaired readers make the keys match. Before that, no id with `&` was renamed, so no existing output changes.

Byte stability on read: the readers change values only for raw bytes holding `&` or a literal tab, LF or CR. Every writer that replays source bytes compares values decoded on both sides, so an unchanged opened part or element keeps its bytes (A11 (a)).

### Helper placement, decided

The rule appears in three private copies, one each in `rdocx-oxml`, `rdocx` and `oxml-core`, beside F-X312's copy in `oxml-opc`. There is no shared format-neutral helper. Under the CLAUDE.md structural rules:
- `oxml-core` is the one crate the Word crates could share. It ships in the `rpptx-vX.Y.Z` family, while `rdocx-oxml` and `rdocx` ship in `vX.Y.Z` (`.claude/commands/release.md:15-21`). If `rdocx-oxml` used a new public `oxml-core` function, the next `v*` `cargo publish` would resolve the registry `oxml-core` 0.15.0 and fail to compile.
- `oxml-opc` cannot depend on `oxml-core`, as F-X312 decided.
- A `pub` helper in `rdocx-oxml` would be new public API, which the registration excludes.
- Unifying the facade escapers would change their bytes for `>` and `'`.

Each copy is a few lines in the file that already owns its crate's attribute writing. The reader rule likewise has two copies: `attribute_text` in `rdocx-oxml` and `word_value_text` in `rdocx` `field.rs`, for the same reason (D2).

### Semver and release family

No public item is added or changed. Outputs and read values change:
- `rdocx-oxml` and `rdocx` (`vX.Y.Z`, workspace version 0.17.0) change written bytes only for values holding tab, LF or CR. They change read values only for R3 attributes whose raw bytes hold `&` or a literal tab, LF or CR. Both were wrong before.
- `oxml-core` 0.15.0 (`publish = true`, `crates/oxml-core/Cargo.toml:5-6`) changes `CustomProperties::to_xml` output for a property `name` (or `fmtid`) holding tab, LF or CR.

The release-family consequence is recorded here and not decided, as in F-X312:
- `oxml-core` ships only in the `rpptx-vX.Y.Z` family. crates.io users of `rdocx`, `rpptx` and `oxml-core` get the custom property fix only once an `rpptx` family release publishes the new `oxml-core`. A `v*` release alone leaves their resolver on the registry `oxml-core` 0.15.0.
- The PyPI `rdocx` and `rpptx` wheels build `oxml-core` from source, so each gets the fix with its own family release.
- The `rdocx-oxml` and `rdocx` changes need only the `vX.Y.Z` release, because they use no new `oxml-core` item.
- **Obligation for whoever prepares the release** (`/release-notes` and `/release`): state this split in the notes. Then either include an `rpptx` family release that carries the new `oxml-core`, or say that Rust registry users keep the old custom property behaviour until one ships. This plan selects no version, tag or publication. F-X312 records the same obligation for `oxml-opc`, so one `rpptx` release can carry both.

### Unchanged

- R1 and R2 readers other than those listed, including R1 normalization of a literal character to a space.
- Element text escaping, namespace declaration values, raw source copies, and the mail merge data, relationship and signature writers.
- Every authoring refusal and its text, and every binding, stub and error type.
- `apply_tint_shade` and theme colour reads.

## Consumer map

| Rule | Entry points and outputs | Shared provider and caller policy | Lifecycle stages compared |
|---|---|---|---|
| Attribute values written with decimal references | Every `rdocx-oxml` part writer, reached by `Document` save, `to_bytes`, Flat OPC and the staged rereads | `escaped_attribute_piece` and `push_attribute_value` in `text.rs` | Model, written bytes, expat read, rdocx reread, unchanged source |
| Facade splices | The `rdocx` sites listed | `rdocx` `lib.rs` `escape_word_attribute` and three extended local escapers | Same |
| Custom properties | `CustomProperties::to_xml`, rdocx and rpptx saves | Private `oxml-core` function | Same, in rdocx and rpptx |
| Decoded R3 values | Every row of Consumers of the R3 values | `attribute_text` in the five `rdocx-oxml` repairs, and `word_value_text` at the two `field.rs` closure sites | Read, lookup, layout and PDF fonts, export, regeneration, reopen |
| Opened preservation | Opened attributes holding references, `&amp;` or `&#38;` | Same providers. Untouched elements keep source spans | Read, unchanged save, regeneration, reread |
| Unchanged | Element text, namespaces, raw copies, refusing routes, mail merge data, relationships, signature | Their own writers | Control legs |

## Behavior contracts and evidence

| Surface or placement | Exact behavior and boundary examples | Primary source identity and location | Local discriminator or pending evidence |
|---|---|---|---|
| `escaped_attribute_piece`, `append_escaped_attribute`, `escape_word_attribute` (`rdocx`), `escape_property_attribute` (`oxml-core`) | `a\tb` gives `a&#9;b`, `a\nb` `a&#10;b`, `a\rb` `a&#13;b`, `a\r\nb` `a&#13;&#10;b`, `a\t\tb` `a&#9;&#9;b`, `\tab\t` `&#9;ab&#9;`. `a&b<c>d"e'f g` gives `a&amp;b&lt;c&gt;d&quot;e&apos;f g` | `text.rs:5174-5186`, quick-xml 0.41.0 `escape.rs:115-117` | A1 |
| Namespace values | `xmlns:x="urn:a b"` keeps the text selector | `text.rs:1184-1186` | A1 control |
| Repaired readers | Raw `R&amp;D` reads `R&D`. `&#38;` and `&#x26;` read `&`. `a&lt;b&gt;c` reads `a<b>c`. `q&quot;u&apos;o` reads `q"u'o`. `Courier&#32;New` reads `Courier New`. A literal tab, LF, CR or CRLF reads as one space each. `a&#9;b` reads a tab. A value without `&` or those characters reads unchanged. A value quick-xml cannot decode (`a&nbsp;b`, `a&b`, `&#0;`) keeps its raw text, and its first regeneration writes it once escaped, after which it is stable | XML 1.0 section 3.3.3, quick-xml `decoded_and_normalized_value`, `escape.rs:44-60` | A3 to A6 |
| Style names, ids, references and fonts, written and reread | `R&D` writes `R&amp;D` and rereads `R&D` on every save. `pq\tA` writes `pq&#9;A` and rereads exactly. `paragraph.style = "R&D"` finds the style after a reopen | Writers and readers above | A6, A13 |
| Consumers | As the Consumers table states | Cited rows | A7 to A9 |
| Unchanged opened parts | Byte-identical, including `&#38;`, `&apos;` and hex references | Part source retention | A11 |
| Custom properties | `name="a&#9;b"` round-trips in rdocx and rpptx. The namespace declarations at `:156` are unchanged | `custom_properties.rs:338-394` | A12 |
| Compatibility | Same bytes as python-docx 1.2.0 on lxml 6.1.3 for tooltip and comment author, and the same decoded style name | `logs/python-docx-attribute-oracle.json` | Recorded fact, no runtime oracle |

## Dependency readiness

The backlog declares `**Depends on**: F-X312` (`docs/hld/14-development-backlog.md:9387`). F-X312 is integrated at 9232dd83 and recorded done at its local provider checkpoint 197309af. The dependency is met for claim, subject to this plan's approval.

This plan relies on F-X312 only for the reference spelling and the shape, both final in source:
- Decimal `&#9;`, `&#10;` and `&#13;`, a CRLF as `&#13;&#10;`, and a literal space.
- F-X312's private helper `escape_relationship_value` (`crates/oxml-opc/src/relationship.rs:1107-1115`): quick-xml `escape`, then `.replace('\t', "&#9;").replace('\n', "&#10;").replace('\r', "&#13;")`, pushed through the raw byte tuple (`:574-596`).
- `escape_word_attribute` and `escape_property_attribute` use this body verbatim. The `rdocx-oxml` selector `escaped_attribute_piece` produces the same bytes.

F-X314 edits no product file that F-X312 edited.

Re-pins applied at 3a81fd2e:
- **Claim Base.** The `rdocx` `document.rs` citations at or after line 43000 move by 8 (header). Recheck at claim against the then-current Base.
- **Test anchors.**
  - Python: F-X313's `test_python_writers_return_id_exhaustion_instead_of_panicking` is at `test_core.py:15390`, after F-X312's `test_external_hyperlink_url_whitespace_round_trips_on_every_route` (`:15123`). The next definition is `_fx268_body_work` at `:15543`. A13 goes between them.
  - rpptx: F-X312's `opened_whitespace_hyperlink_targets_survive_slide_relationship_regeneration` is at `integration.rs:18003`, and A12's rpptx leg goes after it.
  - `rdocx` `integration_test.rs:36243` and the `rdocx-oxml` and `oxml-core` anchors are unchanged.
- **HLD 10 anchor.** The F-X314 sentence goes after F-X313's sentence ending `:1837` ("already do.").
- **Final helper spelling.** `escape_relationship_value`. Nothing changes.
- **Predecessor wheel.** F-X313 fixed be586de6, verified in the header.
- **The `tooltip_tab` delta.** Under Hash harness, against F-X312's final evidence.
- **Release-family obligation.** F-X312's `oxml-opc` obligation and this plan's `oxml-core` obligation can ride one `rpptx` family release.

**F-X313 overlap, resolved.** F-X313 integrated at c1bb5288 and is done at 56655c9a. Its product changes are the `rdocx` `document.rs` hunks above, `html.rs` and `rdocx-py` `paragraph.rs`, and every affected citation is re-pinned here. It did not change `generate_all_samples.rs` or `scripts/hash_baseline.json`, so the sample scan stands.

**F-X315, claimed at 3a81fd2e.** It depends on F-X313 and edits `field.rs` near `:8139` (`embed_image` in rich mail merge). That is away from F-X314's `field.rs` sites (`:6696-6722`, `:7128-7176`, `:12450-12452` and its callers, `:14797-14803`), but in the same file. **F-X314 rechecks these pins at its claim.** If F-X315 has integrated by then, recite every moved `field.rs` line. If not, whichever of the two integrates second reruns the `field.rs` sites, A6, A9 and the Native mutants during `/integrate-feature`. F-X315 does not depend on F-X314 and rechecks nothing for it. Neither moves the hash baseline, so the one-mover rule is not engaged.

## Acceptance criteria

`FX314_WHITESPACE` pairs each value with its written form: `a\tb` with `a&#9;b`, `a\nb` with `a&#10;b`, `a\rb` with `a&#13;b`, `a\r\nb` with `a&#13;&#10;b`, `a\t\tb` with `a&#9;&#9;b`, and `\tab\t` with `&#9;ab&#9;`. `FX314_MARKUP` is `R&D`, `a<b>c` and `q"u'o`. Both sets are spelled as ASCII escapes in Rust and Python. Routes that need a prefix or a non-empty value use the sample after a fixed prefix.

| ID | Input or setup | Expected observation or refusal | Consumers | Local test | Final gate or pending evidence |
|---|---|---|---|---|---|
| A1 | `append_escaped_attribute`, `escaped_attribute_len` and `push_attribute_value` on each `FX314_WHITESPACE` sample, the control `a&b<c>d"e'f g`, and `push_attribute_value(.., "xmlns:x", "urn:a\tb")` | Each written form. Length equals output length. The control equals `append_escaped_source` output. The namespace keeps the literal tab | `rdocx-oxml` | `attribute_values_write_whitespace_as_decimal_references` in `text.rs` `mod tests`, after `collapsed_hyperlink_escaped_attribute_growth_is_reserved_before_construction` (`:46419`). The functions are new, so this test is GREEN only. A2 to A13 carry the predecessor RED | none |
| A2 | Parse a paragraph with a `w:hyperlink` holding `w:anchor="a&#x9;b"`, `w:tooltip="c&#13;&#10;d"`, `w:docLocation="e&#10;f"` and `x:keep="g&#9;h"`, and a run holding `w:rStyle w:val="R&amp;D"` and `w:rFonts w:ascii="F&#9;G"`. Write and reparse. Then run the collapsed path of `:46419` | Written tags hold `a&#9;b`, `c&#13;&#10;d`, `e&#10;f`, `g&#9;h`, `R&amp;D` and `F&#9;G`. Reparse gives the exact values. The collapsed total equals the placeholder length | `rdocx-oxml` | `attribute_values_round_trip_and_are_reserved` in `text.rs` `mod tests`, beside A1. Predecessor RED: literal characters, `R&amp;amp;D`, reparse spaced or raw | none |
| A3 | A styles part with `w:styleId="R&amp;D"`, `w:name w:val="R&#38;D"`, `w:basedOn w:val="B&amp;C"`, `w:next`, `w:link` and `w:aliases` holding `&lt;`, and a `w:name` holding a literal tab. Fallback legs: a second style whose `w:name` is `a&nbsp;b`, a third whose `w:name` is `a&b`, a fourth whose `w:name` is `a&b<TAB>c` with a literal tab (P2-D3), and a `w:styleId` of `x&nbsp;y` referenced by a `w:pStyle` of `x&nbsp;y` | The model reads `R&D`, `B&C` and `<`. The literal tab reads a space. An unchanged write equals the source. Changing one scalar writes `R&amp;D` once and the decimal forms. Fallback: the part parses, and the names read `a&nbsp;b`, `a&b` and `a&b\tc` and the id `x&nbsp;y`, raw, with the tab kept. An unchanged write equals the source. A regenerating write gives `a&amp;nbsp;b`, `a&amp;b` and `a&amp;b&#9;c`, which reparse to `a&nbsp;b`, `a&b` and `a&b\tc`, and a second regenerating write is byte-identical to the first. The reference still resolves to its style | `rdocx-oxml` | `style_identity_attributes_decode_once_and_write_once` in `styles.rs` `mod tests`, after `round_trip_styles` (`:2671`). Predecessor RED: raw `R&amp;D`, then `R&amp;amp;D`. Fallback legs: open, raw read and unchanged write GREEN on both. The second-regeneration stability leg is RED (`a&amp;amp;nbsp;b`, `logs/d1-fallback-x313fixed-be586de6.txt`), and so is the tab leg's first regeneration, which today writes `a&amp;b<TAB>c` with a literal tab (`logs/p2d3-tab-fallback-x313fixed-be586de6.txt`) | none |
| A4 | `w:rFonts` with `w:ascii="Courier&#32;New"`, `w:hAnsi="F&amp;G"` and a literal tab in `w:eastAsia`. Fallback: `w:rFonts w:ascii="a&nbsp;b" w:hAnsi="a&b" w:cs="a&b<TAB>c"` (literal tab, P2-D3), and `w:jc w:val="&nbsp;"`. Non-UTF-8 control (P2-D1): `w:rFonts w:ascii="F\xffX"` and `w:rStyle w:val="F\xffX"`. Separately, `w:tblStyle w:val="T&amp;S"`, `w:tblCaption w:val="a&amp;amp;b"`, `w:tblDescription w:val="c&#9;d"` and `w:tblCaption w:val="m&nbsp;n"` | `Courier New`, `F&G`, a space. Fallback: `a&nbsp;b`, `a&b` and `a&b\tc` raw, a first regeneration writes `a&amp;nbsp;b`, `a&amp;b` and `a&amp;b&#9;c`, and a reparse and second write are stable. Non-UTF-8: each parse returns `Err(OxmlError::Utf8(_))` with the message "UTF-8 error: invalid utf-8 sequence of 1 bytes from index 1", as today. `w:jc` parses and reads no alignment, as today. `T&S`, the caption decoded once to `a&amp;b`, the description with a tab, and the malformed caption kept raw as `m&nbsp;n` | `rdocx-oxml` | `run_fonts_decode_references_once` in `run_properties.rs` `mod tests`, after `shared_run_measurements_preserve_unsigned_signed_and_missing_values` (`:3004`). `table_style_and_caption_decode_once` in `table.rs` `mod tests`, after `parse_table` (`:4031`). Predecessor RED, except the controls GREEN on both: the `a&amp;amp;b` caption (catches M8), the raw-read and unchanged-write fallback legs, `w:jc`, the malformed caption and the non-UTF-8 legs. The fallback stability leg and the tab leg's first regeneration are RED | none |
| A5 | Two themes (P2-D2). The legacy-only theme has minor `a:latin typeface="R&amp;D"` and major `a&nbsp;b`, read with the public legacy `rdocx_oxml::theme::Theme::from_xml`, which has no production caller (D5). The reference-only theme is the office default with minor `typeface="R&amp;D"` and every other value unchanged. It extends the existing control `shared_theme_adapter_matches_the_legacy_theme_projection` (`theme.rs:312`), which compares the legacy projection with `Theme::from(&CT_OfficeStyleSheet::from_xml(..))`. The shared reader refuses `a&nbsp;b` (`oxml-drawing/src/theme.rs:929-939`, `:1362-1369`), so that value stays out of the control | Legacy-only: `minor_font` reads `R&D`, and `major_font` reads `a&nbsp;b` raw. Control: both readers accept the reference-only theme, and the legacy and shared projections are equal on fonts (`R&D`) and colours | `rdocx-oxml` | `theme_latin_typeface_decodes_references` in `theme.rs` `mod tests`, after the control. Predecessor RED on `R&D`. The extended control is RED on the predecessor for the reference typeface (legacy `R&amp;D`, shared `R&D`) and GREEN fixed | none |
| A6 | `word_attribute_values_round_trip_markup_and_whitespace_on_every_writer` in `crates/rdocx/tests/integration_test.rs`, after `author_mail_merge_mappings_use_word_slots` (`:36243`). Native public API for every row of the Writer inventory, with every `FX314_WHITESPACE` and `FX314_MARKUP` value. Rows include `add_style("R&D", ..)` with `based_on`, `next` and `font_name`, a paragraph and a run assigned that style, run font names, `set_document_variable` and `set_compatibility_setting` with every value in `name`, `uri` and `val`, `create_building_block` and `update_building_block` with every value in `name`, `category`, `description` and `gallery`, and the remaining rows of the Writer inventory. A building block field that refuses whitespace today keeps its refusal and message, recorded from the predecessor run, and the leg keeps only the accepted fields | Each call returns. Each saved part holds the written form. `Document::from_bytes(to_bytes)` gives the exact value through each getter, and style lookup by `R&D` succeeds. A second regenerating save keeps the bytes. Rows without a getter are checked by parsing the saved part with `decoded_and_normalized_value` | Native | Predecessor RED: spaced rereads, including `document_variable` and `compatibility_settings`, `R&amp;D`, lookup `Err`, `R&amp;amp;D`. Building blocks reread exactly today through the R2 reader, so their RED is the saved bytes holding a literal tab | none |
| A7 | Same test, font leg. A package rewritten to `w:ascii="Courier&#32;New"`, beside a literal `Courier New` twin. A font embedded with `embed_font("R&D", ..)` from the bundled `LiberationMono-Regular.ttf` bytes and used by a run with `font_name = "R&D"`, then reopened | Both twins resolve to `LiberationMono` in the PDF font resources (`to_pdf` `/BaseFont`) and give equal layout bounds. The reopened run resolves to the embedded face. Bundled fonts only, deterministic font mode | Native, `rdocx-layout`, `oxml-layout`, `oxml-pdf` | Predecessor RED: the reference twin uses `Carlito` (`logs/raw-reader-consumers-predecessor.json`), and the embedded alias misses | none |
| A8 | Same test, export leg. A document with style `R&D` and font `F&G`, saved, reopened and exported to ODT, RTF, HTML and Markdown. Then an opened font `&#233;cole` to HTML | Reread exports equal the fresh document's exports. ODT writes `fo:font-family="F&amp;G"`. The RTF font entry is `F&G`. HTML emits the decoded `école` | Native exports | Predecessor RED: ODT `F&amp;amp;G`, RTF `F&amp;G` (`logs/exports-predecessor.txt`), HTML drops the name | none |
| A9 | Same test, consumer leg, with ids and names `R&D`. A tab leg: an opened fragment source whose style `w:styleId` and paragraph `w:pStyle` both hold the literal `T<TAB>1`, inserted with `insert_document`. Numbering `lvl.p_style` validation and `numbering_level_for_style`. `remove_style` with a header reference. Hyperlink unwrap with a Hyperlink style id. `insert_document` of a fragment whose paragraph uses the style. Rich mail merge of a template whose style conflicts, so it is renamed `R&DMerge1`. TOC `\t "R&D,1"`. `STYLEREF "R&D"` in a field update and in layout. Comparison of two reopened documents using the style and font | Every check passes or finds its target. The renamed style is written `R&amp;DMerge1`, and every reference is renamed and well-formed. No spurious formatting revision. Tab leg: the destination keeps the style, whose model id is `T 1`, and the inserted paragraph resolves to it. A malformed `w:pStyle` of `x&nbsp;y` in a fragment refuses with today's `invalid XML attribute entity` message. Closure function leg in `field.rs` `mod tests` (`style_closure_reads_word_values_like_the_model`): `word_value_attributes` and `word_value_edits` on XML whose `w:pStyle` is `x\xffy` return `Error::Other("invalid XML attribute value: invalid utf-8 sequence of 1 bytes from index 1")`, as today (P2-D1). On `T<TAB>1`, `word_value_attributes` returns the value `T 1`, and `word_value_edits` given the replacement map `{"T 1": "U"}` returns one source edit whose span covers exactly the `w:pStyle` attribute value bytes `T<TAB>1` (pass 3 N2). On `x&nbsp;y` they return the `invalid XML attribute entity` error with today's text | Native | Predecessor RED for numbering, `remove_style`, fragment, rename (unrenamed), TOC, STYLEREF and hyperlink. Comparison, the tab leg, the malformed refusal and the non-UTF-8 closure leg are GREEN controls on the predecessor. The closure function leg on `T<TAB>1` is RED, because the predecessor's closure reads the raw `T<TAB>1`. The integration tab leg is GREEN on the predecessor because both sides read raw (`logs/d1-fallback-x313fixed-be586de6.txt`: the id stays `T<TAB>1`). Under M14 the tab leg is RED, because the closure reads `T<TAB>1` against the model's `T 1` and prunes the style. The implementer records M14 RED. If the closure input holds regenerated rather than source bytes and M14 survives, the row stops for an INT revision rather than being weakened | none |
| A10 | Same test, Flat OPC leg: the hyperlink, comment and `R&D` style documents through `to_flat_opc_bytes` and `from_flat_opc_bytes` | Exact | Native | Predecessor RED | none |
| A11 | Same test, opened leg. A package rewritten so that references sit in `w:tooltip`, a comment `w:author`, `w:tag`, `w:alias`, `w:lvlText`, an unknown `x:keep` on `w:p`, a style `w:name` (`R&#38;D`), `w:rFonts` (`F&apos;G`) and a custom property name. Then (a) `to_bytes` without edits, (b) a body paragraph append, (c) `add_comment`, (d) `add_numbering_definition`, (e) `add_style("Other", ..)`, (f) a custom property set | (a) Every XML part byte-identical. (b) to (f) Regenerated values hold decimal references or the writer's own markup escape, and reread exactly. `R&D` rereads `R&D` and is written `R&amp;D` once | Native | (a) GREEN on both. (b) to (f) predecessor RED | none |
| A12 | A property `name` holding each sample, in a part that also holds an extra namespace declaration `xmlns:x="urn:x"` | `to_xml` holds the written forms and the namespace declaration byte for byte. `from_xml` and `Presentation::from_bytes` read the names exactly | `oxml-core`, rpptx | `custom_property_names_round_trip_whitespace` in `oxml-core` `custom_properties.rs` `mod tests`, after `custom_property_value_types_round_trip` (`:441`). `custom_property_names_keep_whitespace_through_presentation_save` in `crates/rpptx/tests/integration.rs`, after F-X312's `opened_whitespace_hyperlink_targets_survive_slide_relationship_regeneration` (`:18003`). Predecessor RED | none |
| A13 | `test_word_attribute_values_round_trip_markup_and_whitespace_on_every_writer` in `crates/rdocx-py/tests/test_core.py`, after F-X313's `test_python_writers_return_id_exhaustion_instead_of_panicking` (`:15390`) and before `_fx268_body_work` (`:15543`), with a `ws_int25` leg for A16 and a `ws_fallback` leg for the A3 and A4 fallback cases, including `a&b<TAB>c`, through `Style.name`, `Font.name` and an unchanged and regenerating save, plus the non-UTF-8 font open refusing with today's `XmlError` message. Legs `ws_hyperlink`, `ws_comment`, `ws_control`, `ws_insert_control`, `ws_legacy`, `ws_markers`, `ws_picture`, `ws_field`, `ws_compare`, `ws_numbering`, `ws_watermark`, `ws_custom_xml`, `ws_fonts`, `ws_styles`, `ws_custom_properties`, `ws_opened`, `ws_exports`, `ws_font_matching`, covering every row of the Writer inventory and every value | Each call returns. Live and reread getters are exact (`Comment.author`, `.initials`, `ContentControl.tag`, `.alias`, `LegacyFormField.name`, `.default_value`, `.choices`, `Picture.name`, `.description`, `.title`, `Revision.author`, `Font.name`, `Style.name`, `.style_id`, `.based_on`, `.next_style`, `.linked_style`, `Paragraph.style`, `Run.style_id`, `CustomProperty.name`). `paragraph.style = "R&D"` works after a reopen. Saved bytes hold the written forms, and expat reads them exactly. `to_pdf` fonts and exports behave as in A7 and A8 | Python installed | Predecessor RED on every writer, style, font, export and font matching leg. GREEN fixed | Final installed Python suite |
| A14 | Byte controls inside A6 and A13. Values without `&`, tab, LF or CR on every route. `FX314_MARKUP` on the routes whose reader was already R1 or R2 | Saved bytes equal the predecessor bytes, captured from the predecessor run and pinned as literals. No `&#32;` | Native, Python | Predecessor control, GREEN on both | none |
| A15 | Reader controls inside A11 and A13: an opened literal tab, LF, CR and CRLF in `w:tooltip`, comment `w:author`, `w:tag` and style `w:name` | Each reads `a b`, and a regenerating edit writes the space | Native, Python | Predecessor control for the first three. RED for the style name, which holds a raw tab today | none |
| A16 | Q-S961-INT-25 legs, in A6 for Native and in A13 leg `ws_int25` for Python. (a) A package rewritten so a run holds `w:rFonts w:ascii="&#9;X"`, reopened, then exported: Native `Document::to_odt_bytes` (`odt.rs:137`), Python `Document.to_odt()`. Beside it, a fresh run with `font_name = "\tX"` (fresh control). (b) A package rewritten so a style holds `w:name w:val="a&#1;b"`, reopened, then `add_style("Other", ..)`, then `to_bytes()` and `save(path)` onto an existing file. Beside it, a comment `w:author="a&#1;b"` (R1 control), then `add_comment_on_text` | (a) Native `Err(Error::Odt { part: Some("content.xml"), offset: 0, message: "ODT cannot preserve font family at body[0]/run[0]/rPr/font" })` (`odt.rs:4559-4565`, `:2037-2050`). Python `RdocxError` (not a subclass), message `ODT import error in Some("content.xml") at byte 0: ODT cannot preserve font family at body[0]/run[0]/rPr/font`. Atomic: no ODT result is returned, and `to_bytes()` before and after are equal. The fresh control gives the same class and message. (b) The reopened style name reads `a\u0001b`. `add_style` returns, as the R1 comment edit returns today. Every following `to_bytes()` and `save(path)` refuses. Native `Err(Error::Opc(OpcError::InvalidXmlCharacter { part: "/word/styles.xml", code_point: 1, line, column }))` (`oxml-opc/src/error.rs:34-42`). Python `PackageError` (subclass of `RdocxError`), message `OPC package error: /word/styles.xml holds U+0001 at line L, column C, a character XML 1.0 cannot carry`, with L and C pinned from the fixed run. Atomic: the existing destination file is byte-identical after `save`, a repeated `to_bytes()` raises the same error, and no part is written. The unchanged reopened document, before the edit, still saves byte-identical, because `styles.xml` keeps its source. The R1 control gives the same class and message for `/word/comments.xml` on the predecessor (`logs/int25-refusals-fixed2-a54c0b05.txt`: column 316). (c) An opened `w:rFonts w:ascii="&#32;X"` exported to ODT: the same class and message as (a), the family check refusing a leading space, and the fresh control `font_name = " X"` refuses identically today. (d) An opened `w:ascii="&#1;X"` exported to ODT: Native `Error::Odt { part: Some("content.xml"), offset: 0, message: "invalid XML character at body[0]/run[0]/rPr/font" }` (`odt.rs:466`, `:1839-1849`), Python `RdocxError` `ODT import error in Some("content.xml") at byte 0: invalid XML character at body[0]/run[0]/rPr/font`. The fresh control `font_name = "\x01X"` is accepted by the setter and refuses identically at export today. (e) An opened style `w:styleId="a&#1;b"` exported to EPUB: Native `Error::Other("EPUB export error: style identifier contains a character forbidden by XML 1.0")` (`epub.rs:4194-4196`, `:2157-2164`), Python `RdocxError` with that message. The fresh control `add_style(.., style_id="a\x01b")` refuses identically today. (c) to (e) are atomic: no export result, and `to_bytes()` is unchanged by the call | Native, Python | Predecessor RED: (a), (c) and (d) export and return `OdtExportResult`. (b) the style name reads `a&#1;b` and `to_bytes` returns `&amp;#1;`. (e) exports. Fresh and R1 controls GREEN on both (`logs/d1-fallback-x313fixed-be586de6.txt`, `logs/epub-edge-x313fixed-be586de6.txt`) | none |
| A17 | Rerun this plan's six probe scripts on the fixed wheel | Every in-scope row becomes references or single markup escapes. Expat, live and reread are exact. Exports and PDF fonts behave as in A7 and A8. Refusal rows equal the predecessor logs | Python installed | Recorded diagnostic in the progress file | none |
| A18 | Existing controls (Test plan) | Unchanged on predecessor and fixed | All | Named in Test plan | Final gate |

Semantic predecessor RED: A2 to A13 fail on the predecessor through existing API and pass on the fixed source. The exceptions are the named controls, which are GREEN on both: the A3 and A4 fallback open, raw-read and unchanged-write legs, the A4 caption and `w:jc` controls, and the A9 comparison, tab and malformed-refusal legs. A1 is new-function GREEN. A14 and A15 pin what must not move.

Backlog promises and their evidence:
- **Inventory:** Inventory, A17.
- **References so the exact value round-trips:** A1, A2, A6, A10 to A13.
- **Raw-byte reader repair, including `R&D` and the tolerant fallback:** A3 to A6, A11, A13.
- **Consumers, including font matching:** A7 to A9.
- **Custom property names:** A12, A13.
- **Preserved writers on regenerated elements:** A2, A11.
- **Every other byte unchanged:** A14, Hash harness.
- **Existing carriers, predecessor RED and fixed GREEN, independent review and its own labelled commit:** Test plan, checklist.
- **Hash delta declared:** Hash harness.
- **No new public API, file or module:** Approach.

## Test matrix

| Case | Modes or state combined | Expected difference or agreement | Wrong implementation rejected |
|---|---|---|---|
| C1 | Tab, LF, CR, CRLF, repeated, leading and trailing | Exact round trip, decimal references | M1 tab only, M2 CRLF as `&#10;` |
| C2 | `&`, `<`, `>`, `'`, `"`, space, plain | Predecessor bytes per writer | M3 over-escaping a space, M12 replacements before the markup escape, unifying facade escapers |
| C3 | `R&D`, `&#38;`, `&apos;` in style name, id, link, reference, font and theme typeface | Decoded once, written once, stable across saves | M6, M7 and M8 leave a decode out or decode twice |
| C4 | Writer families: `FieldXmlStart`, recipes, tuple, facade, `oxml-core` | Exact on each | M4, M5, M9, M10, M11 |
| C5 | Literal versus reference on read | A literal reads as a space, a reference decodes | A reader that stops normalizing |
| C6 | Unchanged part, untouched element, regenerated element | Source bytes, then exact values | A writer that regenerates unchanged parts, or a raw-keep comparison broken by decoding on one side only |
| C7 | Consumers: lookup, numbering, fragment, rename, TOC, STYLEREF, fonts, exports | Decoded names agree everywhere | M13 leaving the rename splice unescaped, M14 leaving the closure sites on `resolved_element_attribute` |
| C9 | Malformed references (`&nbsp;`, bare `&`, `&#0;`, and `a&b<TAB>c` with a literal tab) in R3 attributes, and non-UTF-8 values | Open, raw read with whitespace kept, unchanged save, then one escaped write and a fixed point. Non-UTF-8 keeps today's error class and message | M15 propagating the decode error (open refusal), M16 falling back to a re-escaped or normalized form, M17 and M18 decoding before the UTF-8 check |
| C8 | Native, Python, Flat OPC, rpptx custom properties | Same values | A route-local workaround |

Omitted axes:
- Header, footer and note stories reach the same writers and readers. The Python legs use body routes plus one header hyperlink.
- `w:id`, `w:type` and other tokens cannot hold these characters.
- Namespace values are excluded.
- WASM and CLI expose none of these writers, and CLI inspect reads the model.
- DrawingML `a:latin` in shapes is outside the registration and unchanged.
- The PDF font name sanitizer is used only for faces without a family name and is not separately tested.

## Rejected alternatives

- **Refusing tab, LF and CR.** The registration asks for an exact round trip, and python-docx round-trips them.
- **Changing `escaped_source_piece` itself.** It also escapes element text (`write_text`, `text.rs:6134-6160`), and tabs would become `&#9;` in `w:t` content.
- **Post-processing serialized bytes.** A literal tab inside a raw preserved source attribute means a space, and rewriting it would change its meaning.
- **Decoding without normalization, the R2 form.** It keeps literal whitespace that every conforming reader turns into a space.
- **Keeping `unescaped_word_val_attr` on top of the repaired reader.** It decodes twice.
- **Refusing illegal character references on read.** That would add a read refusal for documents rdocx opens today. Q-S961-INT-25 offered it as option B, and the user chose A.
- **Propagating a decode failure from the repaired readers.** That would make documents that open today fail to open whenever a style name, id, reference, run font or `w:val` token holds `&nbsp;` or a bare `&`. The INT decided on D1 against a new refusal without a user decision. `table.rs:633-637` documents the same tolerance.
- **Changing `resolved_element_attribute` itself.** It serves 44 `field.rs` callers. Normalizing all of them would read `w:instr` R1 in the facade and R2 in the model (D2).
- **A shared helper in `oxml-core`, or a `pub` helper in `rdocx-oxml`.** The first breaks cross-family publication, and the second is new public API.
- **Unifying the facade escapers.** It changes their bytes for `>` and `'`.
- **Including namespace declaration values.** The resolver compares exact escaped spellings, and URIs carry no whitespace. This includes `custom_properties.rs:156` (D4).

## Test plan

| Timing | Category | Test | Asserts |
|---|---|---|---|
| local scoped | regression | Predecessor export of the claim Base with A2 to A12 and A16 added. A1 is left out because it names functions the predecessor lacks. Commands: `cargo test -p rdocx-oxml --lib -- attribute_values_round_trip style_identity_attributes run_fonts_decode table_style_and_caption theme_latin_typeface shared_theme_adapter_matches_the_legacy_theme_projection`, `cargo test -p rdocx --test integration_test word_attribute_values_round_trip`, `cargo test -p rdocx --lib style_closure_reads_word_values`, `cargo test -p oxml-core --lib custom_property_names`, `cargo test -p rpptx --test integration custom_property_names`. Each runs with its own `CARGO_TARGET_DIR` | RED as A2 to A12 state. GREEN: A11 (a), the A4 caption control, the A9 comparison control, and the A14 and A15 controls. A14 literals are captured here |
| local scoped | regression | The same commands plus `attribute_values_write_whitespace`, on the fixed source in a new target | GREEN on every test |
| local scoped | regression | The A13 Python test on the predecessor wheel, then on a fresh fixed wheel in its own target. Hashes recorded | RED as A13 states. Fixed GREEN on every leg |
| local scoped | regression | Mutants M1 to M18. Each runs in its own export and target, with the five Native commands, including `cargo test -p rdocx --lib style_closure_reads_word_values`, where M18 fails (pass 3 N1). The diff and sha256 are recorded | Each fails exactly the tests named below, and every other test passes |
| local scoped | regression | Existing controls at 3a81fd2e, rerun on predecessor and fixed (list below) | Unchanged, except `shared_theme_adapter_matches_the_legacy_theme_projection`, which A5 extends. An existing assertion that pins a raw `&amp;` reread or a literal whitespace write would be a predecessor pin of the defect. The implementer lists each with its old and new value, and review accepts each explicitly. None is known at 3a81fd2e |
| local scoped | regression | A17 reruns on the fixed wheel | Only the stated rows change |
| local scoped | risk rider | `cargo fmt --all --check`. `cargo check -p rdocx-oxml -p rdocx -p oxml-core -p rpptx --all-targets`. Strict clippy on those crates. `cargo test -p oxml-layout --no-default-features font`. `python3 scripts/prose_check.py` | Pass |
| final sprint | risk rider | `/verify --full`: workspace tests with `--exclude rdocx-py --exclude rpptx-py`, the complete installed rdocx and rpptx Python suites, the hash harness, the WASM check and the publish dry run | Pass. Harness evidence as Hash harness states: identical same-host Base and fixed manifests, XML entries equal to the baseline, and the all-parts scan on the regenerated Base samples with zero hits |

The existing controls named in the fifth row:
- **`rdocx-oxml`:**
  - `collapsed_hyperlink_escaped_attribute_growth_is_reserved_before_construction` (`text.rs:46419`)
  - `parent_field_collapsed_record_kernel_refuses_before_large_header_materialization` (`:34458`)
  - `legacy_form_value_patch_targets_the_expanded_value_attribute_only` (`:44475`)
  - `parse_fld_simple_page` (`:40314`)
  - `shared_theme_adapter_matches_the_legacy_theme_projection` (`theme.rs:312`), extended by A5
  - `round_trip_styles` (`styles.rs:2671`)
  - `fx200_changed_style_scalar_keeps_physical_foreign_attributes_and_started_payload` (`:3616`)
  - `comments_accept_aliases_and_write_fixed_prefixes_in_schema_order` (`comments.rs:681`)
  - `generated_watermarks_write_fixed_prefixes_and_vml_child_order` (`header_footer.rs:1571`)
  - the module filters `content_control`, `font_table`, `numbering`, `run_properties`, `table` and `theme`
- **`oxml-core`:** `custom_property_value_types_round_trip`, `unknown_custom_property_value_is_preserved_verbatim` and `malformed_custom_properties_are_rejected` (`custom_properties.rs:441-500`).
- **`rdocx`:**
  - `author_mail_merge_mappings_use_word_slots` (`integration_test.rs:36243`)
  - `custom_xml_store_rejects_names_values_and_references` (`:29563`)
  - `cargo test -p rdocx --lib comparison`, `odt`, `rtf` and `field`
- **Python:** `test_hyperlinks_are_added_to_paragraphs_and_stories` (`test_core.py:3833`), `test_f286_typed_content_control_payload_repeat_and_refusal` (`:7147`), and F-X312's whitespace test.

Test gate: regression.

Mutants, each a single edit to the fixed source, with the tests that must fail:
- **M1:** `escaped_attribute_piece` maps only `b'\t'`. Fails A1, A2 and A6.
- **M2:** CRLF is written as `&#10;`. Fails A1 and A6.
- **M3:** the selector also maps `b' '` to `&#32;`. Fails A1 and A14.
- **M4:** the hyperlink reservation keeps `escaped_source_len(tooltip)`. Fails A2's collapsed leg only.
- **M5:** `comments.rs:493` keeps the tuple. Fails A6's comment leg.
- **M6:** `run_properties.rs:1093` keeps `from_utf8`. Fails A2, A4, A6 and A7.
- **M7:** `styles.rs:2407-2415` keeps `from_utf8`, while `:265-271` is repaired. Fails A3 and A6.
- **M8:** `table.rs` keeps `unescaped_word_val_attr` over the repaired reader. Fails the A4 caption control.
- **M9:** `xml_attr` keeps only its three original replacements. Fails A6's content control leg (`set_content_control_tag` and list items).
- **M10:** the `Escaped` consumer at `:5891-5900` keeps `escaped_source_piece`. Fails A6's field leg.
- **M11:** `oxml-core` `write_property` keeps the tuple. Fails A12.
- **M12:** the `rdocx` `escape_word_attribute` replaces before escaping. Fails A6's compare leg, which then writes `&amp;#9;`.
- **M13:** `field.rs:7173` keeps `new.as_bytes()`. Fails A9's rename leg with malformed XML.
- **M14:** `word_value_attributes` and `word_value_edits` keep calling `resolved_element_attribute` (unescape only). Fails A9's tab leg.
- **M15:** `attribute_text` propagates `quick_xml::Error::Escape` instead of falling back. Fails the A3 and A4 fallback open legs and the A13 `ws_fallback` leg, because the document fails to open.
- **M16:** the fallback returns `quick_xml::escape::escape(raw)`, or the raw text with literal whitespace normalized. The first variant fails the A3 and A4 raw-read legs (`a&amp;nbsp;b`). The second fails the A3 and A4 `a&b<TAB>c` legs, which read `a&b c` (P2-D3).
- **M17:** `attribute_text` decodes before checking UTF-8. Fails the A4 non-UTF-8 control, whose message becomes "XML error: cannot decode input using UTF-8 ...".
- **M18:** `word_value_text` decodes before checking UTF-8. Fails A9's non-UTF-8 closure leg.

Python and wheel builds are not rerun per mutant. Each mutant lives in a Native function the Native tests reach, and the predecessor RED already discriminates the Python routes.

## HLD impact

- `docs/hld/04-opc-and-packaging.md`, the paragraph at lines 147 to 158, after "A legitimate literal `_x0001_` is preserved.": "Word part, custom property and relationship writers write a tab, line feed or carriage return in an attribute value as `&#9;`, `&#10;` or `&#13;`, because attribute value normalization on read turns a literal one into a space. Namespace declaration values keep their literal form. Every Word attribute reader decodes character and entity references and applies attribute value normalization, so a font name, style name, style identifier or style reference written as `R&amp;D` reads as `R&D` and is written back unchanged. A value that cannot be decoded, such as one holding `&nbsp;` or a bare `&`, is read as its raw text, and its first regeneration writes that text escaped once."
- `docs/hld/08-rendering-spec.md`, the "Native Office font consumption" section (line 3428): "Font names reach resolution decoded, so `w:rFonts w:ascii=\"Courier&#32;New\"` resolves as `Courier New`."
- `docs/hld/10-bindings-spec.md`, the story links paragraph, after F-X313's sentence ending at line 1837: "Attribute strings round-trip exactly, including tab, line feed and carriage return. This covers hyperlink tooltips, comment authors and initials, content control tags, aliases and list items, legacy form field values, permission editors and groups, picture properties, field instructions, comparison authors, list level text and fonts, watermark text, custom XML schema URIs, document variables, compatibility settings, building block properties, font names, style names, identifiers and references, and custom property names. A style named `R&D` keeps that name after a reopen and is found by it."
- `docs/hld/14-development-backlog.md`, the F-X314 entry at lines 9383 to 9393, appended: "The approved contract writes attribute values with decimal references for tab, line feed and carriage return, makes the raw-byte readers decode with XML attribute value normalization while keeping the raw text of a value that cannot be decoded, and adds no authoring or open refusal. The `oxml-core` custom property change carries the `rpptx` family release obligation recorded in the plan." Plus the answers to Q-S961-INT-24 and Q-S961-INT-25. The `BACKLOG.md` and `CURRENT_SPRINT.md` rows are tracker metadata the INT records.

## Risk routing

- **Any parser or serialiser** (`docs/hld/04-opc-and-packaging.md`, `docs/hld/06-presentationml-model.md`). Only attribute value bytes and decoded read values change. Element and attribute order, `xsd:sequence` order, fixed write prefixes, prefix-tolerant reads, `capture_element` subtrees and source spans are untouched. A11 (a) and the reader-class probe prove unchanged parts and untouched elements keep their bytes. A3 proves the style raw-keep comparison still holds with both sides decoded. A12 covers rpptx.
- **Shared semantic behavior with multiple consumers** (`.claude/skills/differential-testing.md`). The consumer map and the Consumers table compare the same values across writers, readers, lookup, numbering, fragments, rename, TOC, STYLEREF, layout, PDF, exports, comparison, Native, Python, Flat OPC and opened regeneration (A2 to A13).
- **Layout, pagination, line breaking, text shaping** (`docs/hld/08-rendering-spec.md`). Decoded `w:rFonts` names change font matching, but only for names whose raw bytes hold `&` or whitespace. Theme fonts reach layout through `oxml-drawing`, which already decodes, so the theme repair changes no layout input (D5). A7 runs in deterministic bundled-font mode. No baseline is re-recorded, because the hash harness samples hold no such name (Hash harness).
- **Theme colour, tint, shade** (`docs/hld/05-drawingml-model.md`). Only the typeface read of the legacy public `Theme::from_xml` changes, which has no production caller. `apply_tint_shade` and the colour reads are untouched. `shared_theme_adapter_matches_the_legacy_theme_projection` runs as a control.
- **Compatibility** (`.claude/commands/design.md`, Design validation). Pinned sources: XML 1.0 sections 3.3.3 and 4.1, quick-xml 0.41.0 `escape.rs` and `decoded_and_normalized_value`, and python-docx 1.2.0 on lxml 6.1.3 as a recorded fact. No runtime oracle, Word or LibreOffice acceptance is claimed.
- **Grammar, scope, compatibility mode or empty collection.** The cases cover one and many characters, leading and trailing, CRLF, literal versus reference, decimal versus hex, markup characters, unchanged versus regenerated, and included versus excluded attributes (C1 to C7).
- **Public API of a published crate** (`docs/hld/10-bindings-spec.md`). No public item is added. Outputs and read values of the published `rdocx-oxml`, `rdocx` and `oxml-core` change. The release-family obligation is in Approach. `/verify --full` covers the publish dry run.
- **A new trait, generic parameter, crate, module or file.** None. The change adds crate-private functions in existing files: `attribute_text` in `rdocx-oxml` `properties.rs`, `escape_word_attribute` in `rdocx` `lib.rs`, `escape_property_attribute` in `oxml-core` `custom_properties.rs`, `word_value_text` in `rdocx` `field.rs`, and the selector helpers in `text.rs`. It removes two forwarding wrappers, `font_table.rs:830-832` and `field.rs:12450-12452`.
- **Not triggered:** no binding, stub, crate edge, feature flag or unit conversion changes.

## Hash harness

Expected unchanged, with evidence.

**What the harness hashes.** `scripts/hash_harness.py` hashes `word/document.xml`, `word/styles.xml` and `word/numbering.xml` (`:42-46`), plus the PNG and three PDF entries, for the seven samples from `crates/rdocx/examples/generate_all_samples.rs`. The PDF and PNG entries also depend on each sample's other parts: headers, footers, `fontTable.xml`, `theme/theme1.xml` and `settings.xml`.

**Static scan of every part (S1).** `scripts/scan_samples_all_parts.py` first proves that the on-disk `samples/*.docx` hashes equal `scripts/hash_baseline.json` (`collect_hashes` against `read_baseline`, no differences). Those files were generated on 2026-11-09, and the harness XML entries are unchanged since. The scan then reads every XML and rels part of every sample: 94 parts and 6621 attribute values (`logs/samples-scan-all-parts.txt`). No value outside a namespace declaration holds `&`, `'`, a tab, a line feed or a carriage return. Therefore:
- The new writers write every attribute value of these samples identically. The rule changes only tab, LF and CR, and the byte stability proof covers the rest.
- Every R3 value the samples produce decodes to itself. That covers style names, ids, references and `w:rFonts` names such as `Arial`, `Times New Roman`, `Courier New`, `Helvetica`, `Georgia` and `Calibri`. Decoding is the identity on raw bytes without `&` and without literal tab, LF or CR. No value takes the fallback, because none holds `&`.
- The samples' theme fonts come from `theme/theme1.xml` through the already decoding `oxml-drawing` path. They are in the scan and hold no `&`.
- So every staged reread inside sample generation, every style lookup and every layout font match sees the same strings. The PDF and PNG inputs are identical, independent of the host.

**The final gate evidence.** The caller reports that `hash_harness.py --check` regenerates the samples and already exits 1 at Base on this host, with PDF and PNG deltas. The `Harness, unchanged` claim therefore rests on three same-host observations:
1. The Base and fixed manifests are identical. Each comes from regenerating the samples with `run_sample_generator` in that tree and running `collect_hashes`. All 49 entries must match.
2. Both manifests' XML entries equal `scripts/hash_baseline.json`.
3. `scan_samples_all_parts.py` rerun on the regenerated Base samples reports zero hits.

A host-dependent PDF or PNG difference from the stored baseline that both Base and fixed share is not a delta of this story.

The tabs in paragraph text (`generate_all_samples.rs:351-366`) are element content, which no change touches. The final `/verify --full` reruns the harness.

Declared deltas to recorded evidence, each a rerun the implementer records:
- **F-X312's whitespace inventory, final evidence.** The file is `/private/tmp/s961-f312-impl-1/logs/whitespace-inventory-fixed.json` (sha256 a5b96e56), the fixed rerun F-X312 recorded for its A13. Row `tooltip_tab` holds `document_xml_tooltip` `"a\tb"`, a literal tab, and `reread_tooltip` `["n/a"]`, as in its base run `whitespace-inventory-base.json` and the design-time log `/private/tmp/s961-f312-design-1/logs/whitespace-inventory-a9214f07.json`. After F-X314, `document_xml_tooltip` becomes `a&#9;b`, and `reread_tooltip` stays `["n/a"]` because Python has no tooltip getter. Every other row of that file is equal, because F-X314 changes no relationship part. F-X312's A13 `A2_digests` `document_xml_all_equal` (`/private/tmp/s961-f312-impl-1/logs/a13.json`) covers documents with no tooltip and no other in-scope value, so it stays true.
- **This plan's predecessor logs:** exactly the in-scope rows change (A17).
- **F-X311 digests and inventories** (`/private/tmp/s961-f311-impl-1/logs/digests-fixed-1.json`, `url-inventory-fixed.json`, `import-inventory-fixed.json`). These author no in-scope value with `&` or whitespace, so they are expected equal. The implementer reruns `digests.py` once to confirm.

## Implementation checklist

- [x] Recheck the claim Base and every re-pin in Dependency readiness
- [x] Predecessor RED on the five Native commands and the Python test. A14 literals captured, wheel hash recorded
- [x] `attribute_text` and reader repairs 1 to 5, with `unescaped_word_val_attr` folded into `get_word_val_attr` and both style reads changed together. Then `word_value_text` at the two `field.rs` closure sites, with `resolved_element_attribute` unchanged
- [x] The `field.rs:7173` rename splice escaped
- [x] `text.rs` selector, length, append and `push_attribute_value`. Switch the `FieldXmlStart`, emitter, recipe, root-merge and reservation users, with measurement and emission changed together
- [x] The 89 free-string tuple pushes, including `settings.rs:3044`, the glossary splices, and removal of the `font_table.rs` forwarding wrapper
- [x] `rdocx` `lib.rs` `escape_word_attribute`, its facade callers including every former `xml_escape_attribute` caller, removal of that forwarder, and the three extended local escapers
- [x] `escape_property_attribute` in `oxml-core` `custom_properties.rs` at `:384-389`, with `:156` unchanged
- [x] Tests A1 to A16 in the named modules, with samples as ASCII escapes
- [x] GREEN on the fixed source and on a fresh fixed wheel. Then mutants M1 to M18, each in its own export and target
- [x] Rerun the existing controls, A17, the F-X311 digests and the attribute site TSVs, and account for every free-string site
- [x] Record the `oxml-core` release-family obligation in the progress file for `/release-notes` and `/release`
- [x] HLD 04, HLD 08, HLD 10 and the HLD 14 F-X314 sentence
- [ ] Final gate harness evidence as Hash harness states
- [x] Labelled behaviour commit `F-X314, round-trip Word attribute values with markup and whitespace`, with `Tests,` and `Harness, unchanged` trailer lines

Checklist note, 2026-11-12, claude INT at batch integration: the local items are implemented and evidenced in the worker records (`~/rdocx-temp-custody-20261112/s961-f314-impl-1`). The labelled behaviour commit landed as c3dd5e7c with the subject `F-X314, preserve tab, line feed and carriage return in Word part attribute values`. The final gate harness item and every final sprint check stay pending.

## Contract closure

Every promised operation has an entry point and an A-ID:
- **Writer rule:** A1, A2.
- **Reader repair and its fallback:** A3 to A5, and A9's closure legs.
- **Native writers and readers:** A6.
- **Consumers:** A7 to A9.
- **Flat OPC:** A10.
- **Opened preservation:** A11.
- **Custom properties in rdocx and rpptx:** A12.
- **Every Python route:** A13.
- **Unchanged bytes and readers:** A14, A15.
- **Newly reachable refusals:** A16.
- **Inventory:** A17.

No public signature, stub or binding changes, so no exposure decision is needed. No cached projection or performance budget is involved. Decoding and escaping are linear in the value, on the read and write paths. F-X312 is integrated and done, and every user question is answered. The INT decided D1 within the accepted scope. The draft stays a draft until the next independent contract pass closes.

## Open questions

| ID | Affected F-IDs and A-IDs | Decision and recommendation | Status and answer/source |
|---|---|---|---|
| Q-S961-INT-15 | F-X314 all | Word part attribute values holding tab, LF or CR read back as spaces | Answered by the user on 2026-11-12: registered as F-X314 at 972180c0, depending on F-X312 |
| Q-S961-INT-22 | F-X314 A3 to A9, A11, A13, HLD 04, HLD 08, HLD 10 | Raw-byte readers for font names, style names and ids, style references and font table names | Answered by the user on 2026-11-12, relayed by the claude INT: include. Repair the readers, including the ampersand double escape, then apply the whitespace rule. Size L. Recorded at 506f907b |
| Q-S961-INT-23 | F-X314 A2, A11, A12 | `docProps/custom.xml` property names, and the preserved attribute writers on regenerated elements | Answered by the user on 2026-11-12, relayed by the claude INT: fold both into F-X314. Recorded at 506f907b |
| Q-S961-INT-24 | F-X314 A5, HLD 04 | Proposed in revision 2 under a provisional ID. The theme `a:latin/@typeface` reader (`theme.rs:188`) is a raw font-name reader in the public `rdocx-oxml` `Theme::from_xml`. Revision 2 said it feeds layout. Contract pass 1 D5 showed that it has no production caller, because layout uses the decoding `oxml-drawing` path. Include it so the public legacy projection agrees with the production one, changing only that read and leaving theme colours and `apply_tint_shade` untouched | Answered by the user on 2026-11-12, relayed by the claude INT, who assigned the number: include the theme typeface reader. The decision stands with the corrected rationale, per the INT's D5 instruction |
| Q-S961-INT-25 | F-X314 A16, Contract | Proposed in revision 2 under a provisional ID. Decoding makes two existing refusals reachable from opened documents: ODT export of a decoded font name holding tab, LF or CR or wrapped in quotes, and the save refusal for a decoded non-XML character from an illegal character reference in an R3 attribute. (A) Accept both as consistency with the fresh and R1 routes. (B) Refuse illegal character references at read. (C) Keep the raw spelling for such values | Answered by the user on 2026-11-12, relayed by the claude INT, who assigned the number: option A, accept both refusals. A16 states their classes, messages and atomicity, including the leading-space ODT case, the ODT `validate_xml_value` case and the EPUB style id case of the same classes (S3) |
| INT D1 | F-X314 A3, A4, A9, A13, Approach | Contract pass 1 D1: undecodable references (`&nbsp;`, a bare `&`, any undefined entity) in the repaired readers would newly refuse the open | Decided by the claude INT on 2026-11-12, not a user question: use a tolerant fallback that keeps the raw value as the predecessor does, and add no open-time refusal. Applied in Approach, The reader repair. A new refusal would have needed a user decision |

## INT clarification 1, 2026-11-12

Recorded by the claude INT from the implementation re-pin and first fixed-source runs. No user decision changes.

**P1, rpptx custom property patch writer.** `crates/rpptx/src/lib.rs` `patch_custom_property` (around line 21392) splices `fmtid` and `name` through `quick_xml::escape::escape` at 21436-21440, outside `oxml_core` `CustomProperties::to_xml`. It serves every `Presentation::set_custom_property` after the first and every set on an opened deck that already has a custom part, so the plan's statement that rpptx output changes the same way held only for the first property of a fresh part. Under Q-S961-INT-23, custom property names are in scope, so F-X314 extends the same whitespace rule to these two spliced values with a private escaper in that file. A12's rpptx leg stays as written and must pass on the fixed source. PresentationML theme `name` splices at lines 8834 and 35751 are outside the Word scope and are recorded as an observation for the INT, not changed here.

**P2, unreachable fallback leg.** `raw_style_attributes` (`styles.rs` 2112-2124) strictly decodes every `w:style` attribute before filtering, so a part holding `w:styleId="x&nbsp;y"` refuses to parse on both the predecessor and the fixed source. F-X314 does not change that refusal. A3 pins it as a control, and the tolerant fallback legs use the readers that actually reach `attribute_text`.

**P3, unchanged write at the model level.** `CT_Styles::to_xml` and `CT_RPr::to_xml` regenerate scalars without retained source, so at the rdocx-oxml level the first write is canonical (`R&#38;D` becomes `R&amp;D`) and A3 and A4 test that first write and its fixed point. Byte-identical unchanged saves are a package-level property carried by A11 (a) and the Python `ws_opened` and `ws_fallback` legs.

**Recorded implementation deviations.** `w:rFonts` extra attributes keep their raw spelling because they are replayed through `push_raw`. `RootMergeAttribute::decoded` stops normalizing whitespace for decoded values so the plan and record root-merge paths agree after the record writer emits references. One more private length helper, `escaped_attribute_value_len`, serves `push_word("xmlns", ..)`.

## INT clarification 2, 2026-11-12

Recorded by the claude INT from the implementation mutant runs. No user decision changes.

**M14.** The integration A9 tab leg cannot discriminate M14, because the fragment style closure reads regenerated bytes, not source bytes, on that route. Under the plan's stop rule the row is revised rather than weakened: the function-level closure leg `style_closure_reads_word_values_like_the_model` in `field.rs` is the M14 discriminator and is RED under M14, and the integration A9 tab leg stays as a behaviour control on the regenerated route.

**M10.** M10 does not reach the A6 field route, which writes through the fldSimple recipe. The updated existing test `instruction_legacy_xml_recipes_keep_lexical_bytes_and_exact_work` is the M10 discriminator and exits 101 under M10. The plan statement that M10 fails A6's field leg is corrected.

**Q-S961-INT-25 save refusal.** A16 (b) on an opened style name keeps source bytes and does not refuse, as clarification 1 recorded. The accepted refusal is evidenced on a route that regenerates a decoded R3 value: an opened run font holding `&#1;X` edited by a run property change refuses every later save with `InvalidXmlCharacter` on `/word/document.xml`, atomically, in Native and as Python `PackageError`.

## INT clarification 3, 2026-11-12

Recorded by the claude INT from independent microscope pass 1 (`~/rdocx-temp-custody-20261112/s961-f314-impl-1/reviews/F-X314-microscope-pass-1.md`, sha256 5fc105b1, 2 defects, 3 smells, 9 nitpicks). No user decision changes.

**A9 malformed fragment reference (pass 1 D1).** The row expected a fragment whose `w:pStyle` is `x&nbsp;y` to refuse through `insert_document` with the `invalid XML attribute entity` message. On the public route the fragment style closure reads regenerated bytes, as clarification 2 records for M14, so the value reaches the closure as `x&amp;nbsp;y`, which decodes. The import succeeds on both the predecessor and the fixed source, and the inserted paragraph keeps its source span `x&nbsp;y` (`native-base-integration6.log`, `FX314 GREEN A9 malformed fragment reference (control)`, and the fixed run). The premise of the row was false on both trees, so no refusal is gained or lost and Q-S961-INT-25 is unaffected. Under the A9 stop rule the row is revised, not weakened: the refusal and its exact text are pinned by the function-level closure leg `style_closure_reads_word_values_like_the_model` in `field.rs` `mod tests`, which calls `word_value_attributes` and `word_value_edits` on `x&nbsp;y`, and the integration leg is a behaviour control that pins the successful import and the kept source span.

**A9 tab leg on the predecessor (pass 1 N9).** The row called the integration tab leg GREEN on the predecessor. It is RED there, because the predecessor model reads the style id raw as `T<TAB>1`, so `source.style("T 1")` is absent (`native-base-integration6.log:293`). The fixed expectation is unchanged, and the observed RED stands as predecessor evidence.

**HLD 04 wording (pass 1 S3).** The approved sentence overstated two rules. The implementation corrects the new HLD 04 paragraph so that it matches the reader classes and the writers: R1 readers decode references and apply attribute value normalization, R2 readers (legacy form field values, `w:instr`, glossary values and `resolved_element_attribute`) unescape references and keep literal whitespace, and table captions and descriptions read as R1 with their raw text fallback. Namespace declaration values keep their literal form in the `rdocx-oxml` writers (A1), while the `rdocx` comparison and document facades that replay namespace bindings write them through the Word attribute escaper. The wording is reviewed with the remediation.

## INT clarification 4, 2026-11-12

Recorded by the claude INT from independent microscope pass 4 (`~/rdocx-temp-custody-20261112/s961-f314-impl-1/reviews/F-X314-microscope-pass-4.md`, sha256 15940483). No user decision changes and no product source changes.

**Style `w:aliases`.** The Problem section and A3 treat `w:aliases` as a decoded style scalar. It is not modelled: it is style child rank 1 (`crates/rdocx-oxml/src/styles.rs:1952`), `style_scalar_rank` admits only ranks 0 and 2 to 11 (`:1977-1979`), so the element is captured into `extra_xml` and replayed byte for byte, with no read and no regeneration. The A3 `w:aliases` value therefore proves verbatim preservation, not decoding.

**Numbering level `w:pStyle`.** The numbering level `w:lvl/w:pStyle` stays an unchanged R1 reader through `typed_leaf_value` (`numbering.rs:3334`, `:3460`, `decoded_and_normalized_value` at `:788-790`) and refuses a value it cannot decode, as before. Only the paragraph property `w:pStyle` (`paragraph_properties.rs:986`) gains the raw text fallback. The HLD 04 paragraph names the readers exactly.

## Local provider checkpoint, 2026-11-13

The claude INT approves the scoped local gate as the genuine LOCAL provider gate for the formal consumer F-X317, under the run-sprint dependency-prefix route. It actually passed:
- predecessor RED and fixed GREEN on 75 Native integration legs.
- the rdocx-oxml A1 to A5 legs.
- the oxml-core and rpptx A12 legs.
- Python A13, 20 of 20 on a composed wheel.
- mutants M1 to M19.
- strict lint, format and prose.
- byte-identical composed, canonical and Base harness manifests.
- independent microscope passes 1 to 5 and composition pass 1, ending at 0 defects and 0 smells.

The provider source is integrated at `671ea8a9`, the squash of the reviewed worker head `bc6babe5`, and is an ancestor of the canonical head F-X317 claims from. The private `escape_attribute_value` in `crates/rpptx/src/lib.rs` that F-X317 reuses is in that source, with one definition and two custom property callers. Every final sprint obligation stays pending, including the complete installed Python suite on the integrated wheel and the hash harness. No AS_BUILT or SPRINT_TRACKER entry is written here.
