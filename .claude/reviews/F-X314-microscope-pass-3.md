# F-X314, all aspects, pass 3

**Reviewed**: the uncommitted working tree of `/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x314-claude`, Base 7f5f04e0. `git diff` has sha256 2f625893, equal to the frozen `F-X314.patch`. It spans 34 files, with 4736 lines added and 262 removed. `RUNS.json` is 3b1b887e.

The diff against my saved copy of the pass 2 worktree diff (aad20dc9) changes only the HLD 04 hunk at `docs/hld/04-opc-and-packaging.md:156`. The last four lines of the paragraph are replaced by five. No product or test file changed. `logs/checks.json` entry `docs-pass2` records exit 0 for `prose_check` and `git diff --check`. No product or test rerun is needed for a documentation-only change.

**Reviewer**: independent, did not write the code. No code or tracked file was changed. No cargo build or test was run.

**Verdict**: 0 defects, 1 smell, 5 nitpicks

## Pass 2 S3, checked against source

The comment reader and the fragment style closure refuse, as stated:
- The comment reader returns `decoded_and_normalized_value(..)?` (`crates/rdocx-oxml/src/comments.rs:445`). So an undecodable value fails the part.
- The fragment style closure `word_value_text` maps `quick_xml::Error::Escape` to `Error::Other("invalid XML attribute entity: ..")` (`crates/rdocx/src/field.rs:7133`). The pinned leg `style_closure_reads_word_values_like_the_model` (`field.rs:23783`) asserts that text.
- The other pre-existing R1 readers I checked also propagate the decode error. These are the font table (`font_table.rs:847`, `:869`, `:898`, `:916`, `:949`), settings (`settings.rs:3597`, `:3681`), content controls (`content_control.rs:109`, `:567`, `:3972`) and custom properties (`oxml-core/src/custom_properties.rs:344`).
- The only fallback in the touched crates is `attribute_text` (`crates/rdocx-oxml/src/properties.rs:525-532`). `font_table.rs:810` is a mention predicate, not a reader.

The trailing table caption content is stated correctly. "Table captions and descriptions read as R1", and they hold the raw text fallback, because both read through the repaired `get_word_val_attr` (`crates/rdocx-oxml/src/table.rs:1063-1068`). The A4 control `table_style_and_caption_decode_once` pins `m&nbsp;n` read raw and `a&amp;amp;b` decoded once.

One part of the repaired list is still misdescribed, so S3 stays open on a new input. See below.

## Defects

None.

## Smells

### S3, the repaired style readers do not fall back for the attributes of `w:style` itself
`docs/hld/04-opc-and-packaging.md:171`

The sentence says "The repaired font, style and `w:val` readers ... read a value they cannot decode ... as its raw text". `CT_Style` parsing first calls `raw_style_attributes` on the `w:style` element (`crates/rdocx-oxml/src/styles.rs:296`). That function strictly decodes every attribute with `decoded_and_normalized_value(..)?` (`styles.rs:2123-2125`) before the repaired `w:styleId`, `w:type` and `w:default` reads run. So a `w:styleId="x&nbsp;y"` refuses the whole styles part with `Xml(Escape(UnrecognizedEntity(2..6, "nbsp")))`, on Base and fixed alike.

The diff's own A3 test pins that refusal (`styles.rs`, `style_identity_attributes_decode_once_and_write_once`, the `fallback_id` block). INT clarification 1 P2 records it as an unchanged refusal. The new HLD sentence therefore promises a fallback for style identifiers that the code refuses.

The style scalar children are correct as stated. `w:name`, `w:basedOn`, `w:next`, `w:link` and `w:aliases` read through `get_word_attr` and fall back. Paragraph, run and table style references (`w:pStyle`, `w:rStyle`, `w:tblStyle`) read through `get_word_val_attr` and fall back.

The fix is documentation only. Narrow "style readers" to the style name and reference readers. Then add that an undecodable attribute of the `w:style` element itself, such as `w:styleId`, refuses the styles part as before. This is the same invariant as pass 2 S3, now failing on a new input, so the ID is retained.

## Nitpicks

- N1, `crates/rdocx-oxml/src/text.rs:1016`: carried. For a namespace URI holding a referenced tab, the Plan and Record root-merge paths can write different bytes.
- N2, `crates/rdocx-oxml/src/text.rs:5495`: carried. A re-recorded `w:fldSimple` rewrites a literal tab in `w:instr` as `&#9;`.
- N5, `crates/rpptx/tests/integration.rs:18121`: carried. The `xmlns:x` sub-leg is reached only on fixed.
- N6, `crates/rdocx/tests/integration_test.rs:38353`: carried. The rich mail merge public route is not exercised.
- N7, `crates/rdocx/src/redaction.rs:1177`: carried. Neither these arms nor the facade namespace sites have a discriminating leg.

The repaired list in the sentence omits the legacy theme `a:latin/@typeface` reader. That reader falls back through `attribute_text(..).ok()` (`crates/rdocx-oxml/src/theme.rs:189-193`). "Font readers" can be read to include it, so I record no separate finding.

## Not found

- **Product and test code.** Nothing changed since pass 2, so the pass 1 and pass 2 conclusions for correctness, contract, panics, ooxml, tests and structure stand.
- **Other wording in the paragraph.** The namespace sentence and the R2 class sentence still match the code.
- **F-X298 composition.** No change since pass 1.
