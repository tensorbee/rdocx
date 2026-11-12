# F-X314, design contract, pass 1

**Reviewed**: `/private/tmp/s961-f314-design-1/F-X314-design.md`, revision 3, sha256 61507b1b062653d7c62a8bab5e985d5fe1e49246fcf4a80ce22273939148913e, 613 lines. Story `### F-X314` in `docs/hld/14-development-backlog.md`. Probes and logs under `/private/tmp/s961-f314-design-1`. Sibling plan `.claude/plans/F-X312-design.md`. Source read at canonical `sprint/s96.1`. The review started at 9dddb9f1. During the review the Base moved to 3a81fd2e (F-X313 integrated at c1bb5288, done at 56655c9a, F-X315 claimed at 3a81fd2e). Product citations below are valid at both commits unless a line says otherwise.

**Reviewer**: independent design contract reviewer, pass 1. I did not write the plan. No builds were run. Read-only Python probes ran against the predecessor fixed2 venv `/private/tmp/s961-f312-impl-1/venv-fixed2` from the session scratchpad.

**Verdict**: not approvable as drafted. 6 defects, 4 smells, 4 nitpicks. The writer rule, the byte-stability argument for writers, the `oxml-core` placement, the release-family obligation and the five binding decisions are faithfully represented. The reader repair adds an undeclared open refusal, the `resolved_element_attribute` change is wider than stated, one mutant is not discriminated, one `oxml-core` site contradicts the namespace exclusion, the theme consumer premise is wrong, and the writer inventory misses the Native-only routes.

## Defects

**D1. The reader repair adds an undeclared open refusal for malformed or unknown references.**
Design lines 225 to 238 replace every R3 read with `decoded_and_normalized_value(..)?`. quick-xml 0.41.0 returns `EscapeError::UnrecognizedEntity` for `&nbsp;` and an unterminated entity error for a bare `&` (`quick-xml-0.41.0/src/escape.rs:295`, `:807`). The `?` makes each one a parse error. The raw readers accept both today:
- `crates/rdocx-oxml/src/styles.rs:2407-2415`, `crates/rdocx-oxml/src/run_properties.rs:1090-1093` and `crates/rdocx-oxml/src/properties.rs:506-517` read with `from_utf8` only.
- Probe on the predecessor wheel: a style `w:name w:val="a&nbsp;b"` or `"a&b"` opens, and `Style.name` reads the raw text. A run `w:rFonts w:ascii="a&nbsp;b"` or `"a&b"` opens, and `Font.name` reads the raw text.
- The R1 comment reader refuses the same bytes for the whole document: `Document.from_bytes` raises `XmlError` "unrecognized entity `nbsp`" and `Cannot find ';' after '&'`.

So after the repair, documents that rdocx opens today fail to open whenever a style name, style id, style reference, run font or any of the 40 `get_word_val_attr` values holds such a reference. Three plan statements are therefore wrong:
- Design line 232 says only "the error text of an invalid value can differ" for the token callers. For example a `w:jc` value that today degrades through `ST_Jc::from_str(..).ok()` would now fail the whole parse.
- Repair 4 (design line 234) removes a documented tolerance: "A malformed entity is kept verbatim rather than failing the parse" (`crates/rdocx-oxml/src/table.rs:633-637`).
- The theme `get_attr` swallows errors with `.flatten()` and `.ok()` (`crates/rdocx-oxml/src/theme.rs:211-220`). Repair 5 does not say whether a malformed typeface becomes an error or `None`.

Q-S961-INT-25 accepts exactly two refusals (design line 613). Rejected alternatives (design line 482) rejects "a read refusal for documents rdocx opens today". The plan must either specify a tolerant fallback, for example keeping the raw text when decoding fails, as `table.rs:638-646` and `text.rs:31097-31101` do, or raise a new user question. It must also add an acceptance row for the malformed-reference open.

**D2. Changing `resolved_element_attribute` reaches 44 call sites, not only the style closure.**
Design lines 123 and 236 describe `crates/rdocx/src/field.rs:14197-14221` as "(style dependency closure and rename)". `grep` finds 44 calls in `field.rs`, including:
- bookmark `w:name` and `w:anchor` (`:14062`, `:14118`)
- `w:instr` (`:13702`, `:14124`, `:14735`)
- `w:fldCharType` (`:10310`, `:14741`)
- relationship and unbound ids (`:13555`, `:14092`, `:14099`), `w14:paraId` (`:15257`) and comment authors (`:10100`, `:10252`)

Moving the helper to R1 changes each of these readers. One consequence: the facade would read `w:instr` normalized while the model keeps reading it R2 through `optional_word_attribute` (`crates/rdocx-oxml/src/text.rs:31082-31106`). The plan says "Legacy and `w:instr`: none" (design line 123), so after the change the two layers read the same attribute two ways. Contract closure pass item 2 requires a consumer inventory for a shared helper whose semantics change. The plan needs one of two fixes:
- list every caller with its before and after behaviour and add discriminating rows
- confine the R1 change to the style-id callers (`:6708`, `:7154`) without adding a new helper, for example through the existing `AttributeNamespace` call shape or local decoding at those two sites

**D3. Mutant M14 is not discriminated by A9 as written.**
M14 (design line 534) keeps `field.rs:14197-14221` unescape-only and claims to fail "A9's fragment leg on an id holding a literal tab". A9 (design line 429) sets up ids and names `R&D` only. For raw `R&amp;D`, `unescape` and the R1 read both give `R&D`, so M14 passes A9. Only a literal tab, LF or CR distinguishes the two readers: unescape keeps it, R1 turns it into a space. A9 needs an opened fragment whose style id or `w:pStyle` holds a literal tab, compared against the repaired model id.

**D4. `custom_properties.rs:156` writes namespace declarations, which the plan says keep the text selector.**
The site pushes `self.extra_namespaces` (`crates/oxml-core/src/custom_properties.rs:54`, `:155-157`). They are filled only by `extra_namespace_declarations`, which keeps `xmlns:*` keys only (`crates/oxml-core/src/xml.rs:469-485`). The plan calls them "extra root attributes" and applies the attribute rule there (design lines 191, 306, 334). A12 asserts that "a preserved root attribute holding each sample" round-trips (design line 432). That contradicts the plan's own exclusion of namespace declaration values (design lines 275, 345 and 485, and the HLD 04 sentence at line 540). The only preserved root attribute is a namespace URI. Either exclude `:156` and drop A12's root-attribute leg, or justify a namespace exception for this one writer.

**D5. The theme typeface consumer premise is wrong. Q-S961-INT-24 still binds, but the evidence must be corrected.**
The production theme for layout comes from `crates/rdocx/src/document.rs:54136-54140` at 9dddb9f1 (`:54144-54148` at 3a81fd2e). That code calls `oxml_drawing::theme::CT_OfficeStyleSheet::from_xml`, which already decodes `typeface` (`crates/oxml-drawing/src/theme.rs:929-939`, `:1362-1369`, and its test at `:60-70`). It then projects through `Theme::from(&CT_OfficeStyleSheet)` (`crates/rdocx-oxml/src/theme.rs:284-285`). `rdocx_oxml::theme::Theme::from_xml`, the raw `theme.rs:188` path, has no production caller. The only callers are its own tests (`theme.rs:317`, `:398`). As a result:
- The Consumers row "Font resolution ... theme typeface ... The escaped spelling is the lookup key" (design line 144) is false for the theme.
- The Q-S961-INT-24 rationale "feeds layout" (design line 612) is false.
- The risk-routing layout sentence (design line 549) is false for the theme.
- The hash section cites `theme.rs:385-392` (design line 561), which is a test fixture inside `mod tests` (`theme.rs:306`), not the samples' theme.

The decision to include the read stays binding, and the change remains confined to the typeface read with `apply_tint_shade` untouched. A5 should be relabelled as a fix to the public `Theme::from_xml` with no product route. The existing control `shared_theme_adapter_matches_the_legacy_theme_projection` (`theme.rs:313`) should be named, extended with a reference typeface so legacy and shared now agree, and added to the Test plan controls.

**D6. The writer inventory omits Native-only public routes and leaves three attribute writers in no family.**
The backlog asks for "the Word part attribute writers that can receive these characters from public input". The Writer inventory is titled and scoped "reached by public Python routes" (design line 83). A6 covers "every row of the Writer inventory" (design line 426). These Native routes write free strings into Word part attributes and appear nowhere:
- `Document::set_document_variable` (`crates/rdocx/src/document.rs:48126` at 9dddb9f1) writes `w:docVar/@w:name` and `@w:val` (`crates/rdocx-oxml/src/settings.rs:3028-3036`). The values are not validated (`settings.rs:1577-1600`) and are read back R1 (`settings.rs:3611-3619`, `:3670-3684`). So a tab rereads as a space today.
- `Document::set_compatibility_setting` (`document.rs:48165` at 9dddb9f1) writes `w:compatSetting` attributes (`settings.rs:3039-3048`). The tuple TSV classifies `settings.rs:3044` `"w:uri"` as a namespace declaration (`logs/tuple-free-string-sites-506f907b.tsv`), so it falls outside the 88 sites the checklist switches.
- `Document::create_building_block` and `update_building_block` (`crates/rdocx/src/building_block.rs:474`, `:537`) write glossary `w:val` metadata through `quick_xml::escape::escape` splices at `crates/rdocx-oxml/src/glossary.rs:1340`, `:1355` and `:1612-1615`. These sites are in `logs/attribute-sites-43d1ab5f.tsv`. They are not `FieldXmlStart`, tuple, recipe or facade sites, so the claim "Each is in one of these families" (design line 171) is false. Their reader `glossary.rs:1968-1990` is R2 (unescape only) and is missing from the Readers table.

Add these rows with A6 legs, reclassify `settings.rs:3044`, and place the glossary splices and reader in a family. Otherwise record an explicit exclusion and the decision behind it.

## Smells

**S1. The hash proof covers fewer parts than the PDF and PNG depend on. The final gate expectation ignores the host-red Base.**
`scripts/scan_samples.py` scans only the 20 hashed XML parts (design line 559). The no-delta argument for PDF and PNG (design lines 561-562) also depends on the samples' `header*.xml`, `footer*.xml`, `fontTable.xml`, `theme/theme1.xml` and `settings.xml`. I reran the same pattern over every XML and rels part of the seven `samples/*.docx` and found no attribute holding `&`, `'`, a tab, LF or CR. So the conclusion holds, but the plan should scan all parts. The proof is static: it shows that layout inputs decode to identical strings, and it does not depend on host rendering. On this host, though, the caller reports that `hash_harness.py --check` already exits 1 at Base with PDF and PNG deltas. The final gate row "Pass, harness unchanged" (design line 498) and the `Harness, unchanged` trailer (design line 586) cannot be observed there. The plan should name the evidence it will accept: the same-host Base and fixed manifests are identical, and the XML entries equal the baseline. `scan_samples.py` also reads the on-disk samples (dated 9 Nov) rather than regenerating them, which the plan should state.

**S2. The Base has moved, and the conditional re-pins are now due.**
F-X313 is integrated (c1bb5288) and done (56655c9a). F-X315 is claimed (3a81fd2e). Effects:
- In `crates/rdocx/src/document.rs`, lines after 42984 shift by 8, for example the watermark `rFonts` escape moves from `:43562` to `:43570`.
- `crates/rdocx-py/tests/test_core.py:15229` is now `_FX313_EXHAUSTED`, and F-X313's test is at `:15390`.
- `docs/hld/10-bindings-spec.md:1829-1840` now carries F-X313's sentence after F-X312's.
- `crates/rdocx/src/html.rs` and `crates/rdocx-py/src/paragraph.rs` changed.

The plan's at-claim rule (design line 410) covers this. Contract closure pass item 5 asks for the recheck against the current integrated Base, so the next revision should re-pin now. `generate_all_samples.rs` is unchanged, so the sample scan is not invalidated.

**S3. The newly reachable ODT refusals are understated.**
Q-S961-INT-25 and the Consumers row describe the ODT refusal as a decoded name "holding a tab, LF or CR, or wrapped in quotes" (design lines 147, 613). `validate_font_family_projection` compares against `normalized.trim()` (`crates/rdocx/src/odt.rs:2037-2046`), so a leading or trailing space from `&#32;` is also newly refused. `validate_xml_value` (`odt.rs:466`) refuses a decoded non-XML character before the family check. The EPUB `ensure_xml_value` edge is noted at design line 151 but not under Q-S961-INT-25. These fit the accepted option A, but A16 should list them, or state that they are covered, with one discriminating example.

**S4. A forwarding wrapper is kept while another is removed for the same reason.**
Design line 295 makes the body of `field.rs:12450-12452` `xml_escape_attribute` "this call", which leaves a function that only forwards to `escape_attribute_value`. CLAUDE.md "Structural rules" forbids wrappers that only forward, and the plan removes `font_table.rs:830-832` on exactly that ground (design line 265). The callers should call `escape_attribute_value` directly.

## Nitpicks

**N1.** Design line 282 adds a crate-level `escape_attribute_value(value)` to `crates/rdocx/src/lib.rs`. A private `escape_attribute_value(value, quote)` with different semantics already exists at `crates/rdocx/src/redaction.rs:1169`. Two different functions under one name in one crate is avoidable confusion.

**N2.** The HLD 04 anchor paragraph runs from line 147 to line 158, and the anchor sentence "A legitimate literal `_x0001_` is preserved." is on line 158 (`docs/hld/04-opc-and-packaging.md:158`). Design lines 204 and 540 say 147 to 157.

**N3.** M9 (design line 529) says "Fails A6's control leg". It should name the content control leg, because "control" is also used for the byte controls in A14.

**N4.** A13's getter list (design line 433) omits `Style.linked_style`, although `w:link` is in scope (design line 101) and the Python getter exists.

## Verified facts

- **R3 reader sites** match source: `run_properties.rs:1090-1101`, `properties.rs:506-517`, `styles.rs:265-271`, `:2402-2415`, `:2436-2450`, `theme.rs:188` and `:211-220`, `table.rs:638-646`. `w:pStyle`, `w:rStyle` and `w:tblStyle` go through `get_word_val_attr` (`paragraph_properties.rs:986`, `run_properties.rs:1078`, `table.rs:1064`). The font table and numbering readers are R1 (`font_table.rs:889-905`, `numbering.rs:736-753`, `:774-794`).
- **No double decode in consumers.** No consumer in `rdocx`, `rdocx-layout`, `rdocx-html`, `oxml-layout`, `rdocx-py` or `rdocx-cli` unescapes the model style or font values (grep for `unescape`). Repair 4 removes the only stacked unescape, and A4's `a&amp;amp;b` caption discriminates M8.
- **`write_style_string` comparison.** Both the model value and `preserved_style_attribute` go through `get_word_attr` (`styles.rs:2403-2415`, `:2436-2450`), so repairing that one function keeps the comparison symmetric. Predecessor probe: after `add_style("Other")` on an opened document, another style's name `a&#1;b` is rewritten as `a&amp;#1;b` and `R&amp;D` as `R&amp;amp;D`. So that path regenerates names, which supports the A16 (b) refusal expectation once decoding lands. The save refusal checks literal characters only (`crates/oxml-opc/src/package.rs:1694-1705`).
- **The `field.rs:7173` hazard is real.** `word_value_edits` splices `new.as_bytes().to_vec()` unescaped (`crates/rdocx/src/field.rs:7154-7176`), and the keys come from `resolved_element_attribute` (`:7154-7160`). The replacement ids elsewhere in `add_identity_attribute_edit` (`:14681-14697`) are generated by `allocate_name` (`:13931-13935`), so they cannot carry markup or whitespace.
- **Writer byte stability holds.** The quick-xml `(&str, &str)` tuple escapes with the five-character selector, and the `(&[u8], &[u8])` tuple copies bytes unchanged (`quick-xml-0.41.0/src/events/attributes.rs:416-455`, `src/escape.rs:115-117`). `escaped_source_piece` is that same selector (`crates/rdocx-oxml/src/text.rs:5177-5186`). `xml_attr` (`content_control.rs:2238-2243`) and `xml_attribute` (`bibliography.rs:1883-1888`) leave `>` and `'` literal. `redaction.rs:1169-1185` honours the quote character. Appending three whitespace arms or replacements after each escaper changes no other byte.
- **Leaving `escaped_source_piece` alone is correct.** It also serves element text (`text.rs:6140-6150`) and the root namespace pieces (`:30475-30476`, `:30551-30555`). `produce_imported_xml` (`text.rs:4857-4884`) is reached only from tests through `source_imported_field_xml` (`crates/rdocx-oxml/src/document.rs:8248`).
- **Removing `font_table.rs:830-832` is safe.** The wrapper only forwards to the escaping tuple, and its values are decoded on read.
- **`oxml-core` adds no public item.** It is `publish = true` at 0.15.0 (`crates/oxml-core/Cargo.toml:5-6`) and ships only in the `rpptx-vX.Y.Z` family (`.claude/commands/release.md:15-21`). rpptx re-exports the same `CustomProperties` (`crates/rpptx/src/lib.rs:31`), so its change is identical by construction. The release-family obligation is stated and left undecided, as in F-X312.
- **F-X312 precedent.** The helper `escape_relationship_value` matches the plan's body (`crates/oxml-opc/src/relationship.rs:1107-1115`). The F-X290 writer `push_merge_attribute` uses the same decimal spelling (`field.rs:23343-23358`).
- **Test anchors at 9dddb9f1.** `text.rs:46419`, `styles.rs:2671`, `run_properties.rs:3004`, `table.rs:4031`, `theme.rs` `mod tests` at `:306`, `crates/rdocx/tests/integration_test.rs:36243`, `crates/rpptx/tests/integration.rs:18003`, `custom_properties.rs:441` and `test_core.py:15123` exist as named. Every new test lands in an existing file or integration binary.
- **A16 evidence.** The A16 (a) Native error shape matches `odt_error` (`odt.rs:4559-4565`). The predecessor refusal log `logs/int25-refusals-fixed2-a54c0b05.txt` records the R1 comment control, `PackageError`, line 1, column 316, with atomic destination and repeatability.
- **`apply_tint_shade` is untouched** by every listed change.
- **Size L is honest** for central writer changes, about 88 tuple sites, about 20 facade sites, six reader repairs, 18 acceptance rows and 14 mutants. Apart from S4, there is no new module, trait, generic, file or public item.

## Not completed

- The 285 `FieldXmlStart` call-site count and the per-site completeness of the 88 free-string list were not recounted. Only the classification error at `settings.rs:3044` was checked.
- Every Consumers-table citation was not opened. Those driving D2, D5 and the verified facts were.
- No build, test, mutant, hash harness or wheel run.
- The remaining "ns" rows of the tuple TSV (`content_control.rs:491`, `glossary.rs:398`, `properties.rs:677`, `text.rs:9750`, `:10581`, `:22122`) were not each checked to confirm that the name is always `xmlns` or `xmlns:*`.
