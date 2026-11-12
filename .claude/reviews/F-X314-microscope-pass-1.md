# F-X314, all aspects, pass 1

**Reviewed**: the uncommitted working tree of `/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x314-claude`, branch `work/f-x314-claude`, claim Base 7f5f04e0. `git diff` has sha256 1268c6be, equal to the frozen `F-X314.patch`. It spans 34 files, with 4548 lines added and 262 removed. That is 27 product and test files under `crates/` and four HLD files. Contract: `.claude/plans/F-X314-design.md` at canonical HEAD, with INT clarifications 1 and 2, and design contract passes 1 to 3.

**Reviewer**: independent, did not write the code. No code or tracked file was changed. No cargo build or test was run. Recorded runs were consumed from the custody root, and their assertions and inputs were read.

**Verdict**: 2 defects, 3 smells, 9 nitpicks

## Defects

### D1, the A9 malformed fragment refusal is unmet and no INT revision records the change
`.claude/plans/F-X314-design.md:471`
`crates/rdocx/tests/integration_test.rs:38358`

A9 states: "A malformed `w:pStyle` of `x&nbsp;y` in a fragment refuses with today's `invalid XML attribute entity` message." Its evidence column calls this refusal a GREEN control on the predecessor. The leg at `integration_test.rs:38358-38380` asserts the opposite. The import succeeds, and the destination body holds `<w:pStyle w:val="x&nbsp;y"/>`. `logs/native-base-integration6.log:306` shows the same success on Base. So the plan's premise was false on both trees. The public route never hands the closure the malformed source bytes, because the closure reads regenerated `x&amp;nbsp;y`.

The refusal now exists only at function level in `crates/rdocx/src/field.rs:23783`, `style_closure_reads_word_values_like_the_model`. That leg calls `word_value_attributes` and `word_value_edits` directly. It does not prove the A9 observation, which names a fragment insert.

INT clarification 2 (`.claude/plans/F-X314-design.md:691-699`) revises the A9 tab leg for M14 only. The malformed leg was changed after that clarification and is recorded only in the worker progress file, under "Gap closure after clarification 2". A9's own stop rule says a row that cannot discriminate "stops for an INT revision rather than being weakened". So the row needs an INT revision before completion. The revision should replace the refusal with the observed behaviour: the import succeeds on both trees, and the destination keeps the source span. It should also name the function-level leg as the refusal carrier. This needs a contract record, not a code change. No route gains or loses a refusal, so the user's Q-S961-INT-25 decision is unaffected.

### D2, the promised A9 STYLEREF layout leg is missing
`crates/rdocx/tests/integration_test.rs:38382`
`crates/rdocx-layout/src/engine.rs:9448`

A9's input names "`STYLEREF "R&D"` in a field update and in layout". The Consumers table cites two separate consumers: the layout resolver at `rdocx-layout/src/engine.rs:9448-9493` and the facade evaluator in `rdocx` `field.rs`. The leg at `integration_test.rs:38382-38398` runs only `update_fields` and checks paragraph text. The F-X314 Native block and the Python A13 diff contain no layout, render or positioned-output check of a STYLEREF field. A grep of both for `STYLEREF` and `layout` finds only the field update leg. M7 kills "A9 STYLEREF" through the field update path only (`logs/mutant-summary.txt`).

The layout path builds its aliases from `style.name` and `style.style_id` (`engine.rs:9448-9456`). It is plausibly fixed by the repaired readers, but no recorded run proves it. A wrong implementation that decoded names only in the facade evaluator would pass every current leg. Add a layout or render leg for a reopened document. For example, check the positioned STYLEREF result text, or check `to_pdf_deterministic` page text, against the fresh twin. It must be RED on Base.

## Smells

### S1, A7 uses system font discovery where the contract requires deterministic bundled fonts
`crates/rdocx/tests/integration_test.rs:37306`
`crates/rdocx-py/tests/test_core.py:16000`

A7 (`.claude/plans/F-X314-design.md:469`) says "Bundled fonts only, deterministic font mode", and CLAUDE.md requires deterministic font mode for rendering evidence. Both `fx314_pdf_fonts` and `_fx314_pdf_fonts` call `to_pdf()`. Under the default `system-fonts` feature of `rdocx` (`crates/rdocx/Cargo.toml:20`), that route uses `FontManager::new()`, which loads system fonts (`oxml-layout/src/font.rs:1487-1501`). `query_family` asks fontdb for the requested family first and tries `map_font_name` fallbacks only after that (`font.rs:2834-2890`). So the `LiberationMono` assertion depends on what the host discovers. This host has `/System/Library/Fonts/Supplemental/Courier New.ttf`. The run passed here, but nothing in the leg pins that outcome to the contract. `to_pdf_deterministic` exists (`crates/rdocx/src/document.rs:53368`) and is already used elsewhere in the same file.

In the same leg, the plan's "give equal layout bounds" is not asserted in Native. The embedded face leg asserts only that the fonts equal the fresh document's fonts and that `Carlito` is absent (`integration_test.rs:38098-38105`). It never asserts the embedded face positively.

### S2, the A11 (a) unchanged save compares two saves, not the opened source
`crates/rdocx/tests/integration_test.rs:38527`
`crates/rdocx-py/tests/test_core.py:16323`

A11 (a) promises "Every XML part byte-identical" for an opened package saved without edits. The Inventory row "Any opened package saved without edits" says the same thing about the package that was opened. Both legs take `source = opened.to_bytes()` and then assert that a reopen of `source` saves to the same parts. That checks idempotence after the first save. It does not compare the rewritten package that `fx314_rewritten` built. A regression that regenerated a part on the first save of an opened document would pass. Examples are re-escaping `&apos;`, `&#9;` or `R&#38;D`. The later style name assertion (`integration_test.rs:38600`) covers `styles.xml` after an edit, but not the other carriers. Compare `fx314_xml_parts(&opened.to_bytes())` with the parts of the rewritten package.

### S3, the HLD 04 sentence states the reader and namespace rules more broadly than the code
`docs/hld/04-opc-and-packaging.md:162`

The added text says "Every Word attribute reader decodes character and entity references and applies attribute value normalization". The plan deliberately leaves the R2 readers unescape-only: `w:instr`, legacy `w:ffData` values, glossary `w:val` and `rdocx` `resolved_element_attribute` (`.claude/plans/F-X314-design.md`, Readers table, R2 row). Those readers do not normalize a literal tab, LF or CR. The same paragraph says "Namespace declaration values keep their literal form". The facade sites now pass namespace declaration values through `escape_word_attribute` (`crates/rdocx/src/comparison.rs:3438`, `:6677`, `:13885`, `crates/rdocx/src/document.rs:2971`, `:4990`, `:5022`). So a referenced tab in an opened URI is written as `&#9;` there and as a literal tab by `push_attribute_value` in `rdocx-oxml`.

The text is the plan's approved HLD wording, so the implementation follows the plan. Under the microscope rule, though, following a contradictory plan is still a contract finding. The spec now promises behaviour that the R2 readers do not have. Narrow the sentence to the repaired readers, or name the R2 exception, and state the namespace rule per writer family.

## Nitpicks

- `crates/rdocx-oxml/src/text.rs:1016`: the `Decoded` arm no longer normalizes, which is right for attribute values. For namespace declarations, though, the record writer still uses the text selector (`text.rs:1589-1592`), and the Record path then normalizes on read. So for a namespace URI that holds a referenced tab, the Plan and Record paths now write different bytes, a literal tab against a space. Both read the same, and the input is pathological.
- `crates/rdocx-oxml/src/text.rs:5495`: `field_source_pieces_equal` now treats an R2 source attribute with a literal tab, LF or CR as changed. A re-recorded `w:fldSimple` therefore rewrites such a `w:instr` as `&#9;`, which follows the writer rule applied to the R2 model value. Older rdocx output holds such literal tabs. This consequence is neither stated nor tested.
- `crates/rdocx/tests/integration_test.rs:36487`: no A14 control value holds a space. The A14 "No `&#32;`" observation is therefore checked only on routes whose prefix already holds one. M3 is killed by `field_instruction` and the unit tests, not by the A14 pins.
- `crates/rdocx/tests/integration_test.rs:37971`: building block `gallery` is fixed to `docParts`. A6 asks that a refusing field keep its predecessor refusal and message as a pinned record, and the `gallery` enumeration refusal is not recorded.
- `crates/rpptx/tests/integration.rs:18053`: the rpptx A12 leg has no extra `xmlns:x="urn:x"` declaration. The `oxml-core` leg covers it.
- `crates/rdocx/tests/integration_test.rs:38250`: the `R&DMerge1` rename runs through fragment import, which shares `word_value_edits`. The rich mail merge public route named in A9 is not exercised.
- `crates/rdocx/src/redaction.rs:1177`: the three new match arms have no discriminating leg, and neither do the facade namespace envelope sites listed in S3. Reverting any of them fails no recorded test.
- `docs/hld/10-bindings-spec.md:1838`: the sentence lists field instructions as round-tripping exactly. The model trims a trailing tab, so the test appends `z` (`integration_test.rs:37100`).
- `crates/rdocx/tests/integration_test.rs:38282`: A9's evidence column calls the integration tab leg GREEN on the predecessor. It is RED on Base (`logs/native-base-integration6.log:293`), because it asserts the model id `T 1`, which the plan's own expected observation requires. The plan evidence is internally inconsistent. The test follows the expected observation.

## Changed existing pins, decided

- **Accepted.** `instruction_legacy_xml_recipes_keep_lexical_bytes_and_exact_work` (`crates/rdocx-oxml/src/text.rs:33122`, expected values at `:33130-33142`). The value is a regenerated legacy `q:val` attribute. The old pin wrote a literal CR, which XML end-of-line handling and attribute value normalization read back as a space. That is the F-X314 defect in a `FieldSourcePiece::Escaped` recipe, a family the plan switches by name ("legacy `w:val` patches"). The work assertion uses `expected.len()`, so the ledger charge moves with the bytes. Markup bytes and the quote style are unchanged. Historical RED is real: the fixed tree failed it before the pin update (`logs/native-fixed-ctl-oxml.log:1088`) and passed after (`native-fixed-ctl-oxml2.log`, with the `text.rs` sha256 equal to the final file).
- **Accepted.** `run_root_plan_direct_merge_legacy_scope_transcripts` (`crates/rdocx-oxml/src/text.rs:39119`, transcripts at `:39173-39174`). The opaque root attribute was decoded from `&#9;`. The old Source path wrote a literal tab, which reads as a space, and the old Publication path wrote a space. Both lost the value, and they disagreed. Both now write `&#9;`. That is the writer rule for root-merge `Decoded` attributes, which the plan lists, plus the root-merge deviation recorded in INT clarification 1. Its namespace caveat is the first nitpick. Historical RED on the fixed tree: `native-fixed-ctl-oxml.log:1224`.

## Writer claims checked

- **Base 71 RED, 2 GREEN, and fixed 73 of 73.** Confirmed from `logs/native-base-integration6.log` and `native-fixed-integration6.log`. The fixed run compiled `rdocx` and `rpptx` from `trees/fixed`, whose key files equal the worktree (`text.rs` 3c307f84, `field.rs` c2c5bb24, `integration_test.rs` 79e2441e). The two Base GREEN legs are A9 comparison and the A9 malformed control.
- **Hyperlink unwrap leg** (`integration_test.rs:38296`). It is discriminating. The run spells `H&#38;L` while the style part holds `H&amp;L`, so only a decoded comparison on both sides clears it. Base is RED.
- **TOC leg** (`integration_test.rs:38334`). It is discriminating. Base gives `entry_count` 0, fixed gives 1. Entry recognition and retarget are not separately asserted, which the plan's "every check passes" tolerates.
- **Python A13.** `a13-base-2.log` has 20 failed, `a13-fixed-2.log` has 20 passed.
- **Mutants** (`logs/mutant-summary.txt`). M1 to M19 are each killed. M10 is killed only by the updated legacy recipe pin, and M14 only by the closure leg, as INT clarification 2 records. M19 was regenerated after the rename.
- **Harness.** `harness-base-manifest.json` and `harness-fixed-manifest.json` are byte-identical (`cmp`), with 49 entries. The fixed all-parts scan reports 94 parts, 6621 attributes and 0 hits.
- **Pre-existing failure.** `comparison::tests::issue430_body_reference_split_keeps_unique_ids_and_exact_surrounding_payload` fails on Base (`native-base-ctl-rdocx-lib.log:57`) and on fixed (`native-fixed-ctl-rdocx-lib.log:57`) at the same assertion. It is not F-X314. The INT is investigating it.
- **Evidence note.** `fixed-ctl-rdocx-lib` and `fixed-closure` ran on `text.rs` d38a8d57, before the pin update and rustfmt. The `text.rs` hunks of `F-X314-wip.patch` and `F-X314.patch` differ only by formatting and the two test pins, so those runs still stand.

## F-X298 composition (canonical b6cb26d0 and later)

`git diff 7f5f04e0 HEAD -- crates` adds or removes no `push_attribute`, `quick_xml::escape::escape`, `xml_escape_attribute`, `escaped_source_*`, `get_word_val_attr` or raw `from_utf8(&attr.value)` line. So F-X298 adds no new attribute writer or raw reader that would escape the F-X314 rule. The shared files are `rdocx-oxml` `text.rs`, `document.rs`, `content_control.rs` and `glossary.rs`, and `rdocx` `field.rs`, `comparison.rs`, `document.rs`, `bibliography.rs`, `building_block.rs` and `content_control.rs`. Expect textual conflicts near the edited hunks.

F-X298's `Arc` copy-on-write of the glossary and body models (`building_block.rs`, `glossary.rs:415`) does not change any reader or writer F-X314 edits. The composed tree must rerun the A6 building block legs and the `field.rs` closure leg, because F-X298 rewrites large parts of `field.rs`. The A12 rpptx leg and the `rpptx` `escape_attribute_value` helper are untouched by F-X298.

## Not found

- **panics.** The new code adds no `unwrap`, `expect`, indexing or slicing on untrusted input. The `append_escaped_attribute` slices are bounded by `enumerate` indices. Length helpers use `checked_add`.
- **ooxml.** Child order, write prefixes and `capture_element` subtrees are unchanged. The only byte changes are attribute values holding tab, LF or CR. Namespace declaration values keep the text selector in `rdocx-oxml`, and the facade exception is S3.
- **structure.** No new trait, generic, module or file. `push_attribute_value`, `append_escaped_attribute` and `attribute_text` are crate-private. `escape_word_attribute` is `pub(crate)`. Two forwarding wrappers are removed as planned. The extra private `escaped_attribute_value_len` was recorded by INT clarification 1.
- **correctness of the repaired readers.** `attribute_text` checks UTF-8 first and falls back only on `quick_xml::Error::Escape`. `word_value_text` matches `resolved_element_attribute`'s namespace selection and error text. Both sides of the style raw-keep comparison decode. The rename splice is escaped. A search of `rdocx` for unescaped splices of a now-decoded style id, name or font found none.
