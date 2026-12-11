# F-X314, all aspects, pass 4

**Reviewed**: the uncommitted working tree of `/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x314-claude`, Base 7f5f04e0. `git diff` has sha256 1ee19933, equal to the frozen `F-X314.patch`. It spans 34 files, with 4739 lines added and 262 removed. `RUNS.json` is 43dd343f.

**Scope**: Only the HLD 04 hunk changed, which I confirmed two ways:
- The worktree diff without `docs/hld/04-opc-and-packaging.md` has sha256 f3a2e268.
- The pass 2 diff (aad20dc9) without that file also has sha256 f3a2e268.

The pass 3 delta was HLD 04 only, so nothing else moved since pass 3. `logs/checks.json` entry `docs-pass3` records exit 0 for `prose_check` and `git diff --check`.

**Reviewer**: independent, did not write the code. No code or tracked file was changed. No cargo build or test was run.

**Verdict**: 0 defects, 1 smell, 5 nitpicks

## The new sentence, checked reader by reader

| Listed reader | Read path | Undecodable value |
|---|---|---|
| Fonts (`w:rFonts`) | `attribute_text` (`crates/rdocx-oxml/src/run_properties.rs:1095`) | Raw text, as stated. Pinned by A4 |
| `w:val` tokens | `get_word_val_attr`, then `attribute_text` (`crates/rdocx-oxml/src/properties.rs:515`) | Raw text, as stated. `w:jc` is pinned by A4 |
| `w:name`, `w:basedOn`, `w:next`, `w:link` | `get_val_attr`, then `get_word_attr`, then `attribute_text` (`crates/rdocx-oxml/src/styles.rs:338-341`, `:2409-2412`) | Raw text, as stated. `w:name` is pinned by A3 |
| `w:aliases` | Not read. `style_scalar_rank` admits ranks 0 and 2 to 11 only (`styles.rs:1977-1979`), and `w:aliases` is rank 1 (`:1952`). So it is captured verbatim into `extra_xml` (`styles.rs:376-380`) and replayed byte for byte | No raw-text read, and no escaped regeneration. See S3 |
| `w:pStyle` in paragraph properties | `get_word_val_attr` (`crates/rdocx-oxml/src/paragraph_properties.rs:986`) | Raw text, as stated. The A9 malformed control opens such a body paragraph |
| `w:pStyle` in a numbering level (`w:lvl/w:pStyle`) | `typed_leaf_value`, with `decoded_and_normalized_value(..)?` (`crates/rdocx-oxml/src/numbering.rs:3334`, `:3460`, `:788-790`) | Refuses. See S3 |
| `w:rStyle` | `get_word_val_attr` (`run_properties.rs:1080`) | Raw text, as stated |
| `w:tblStyle` | `get_word_val_attr` (`crates/rdocx-oxml/src/table.rs:1049`) | Raw text, as stated |
| Table caption and description | `get_word_val_attr` (`table.rs:1063-1068`) | Raw text, as stated. Pinned by A4 |
| `w:style` element attributes | `raw_style_attributes`, strict (`styles.rs:296`, `:2123-2125`) | Refuses, as stated |
| Comment reader, fragment style closure | `comments.rs:445`, `crates/rdocx/src/field.rs:7133` | Refuse, as stated |

## Defects

None.

## Smells

### S3, two listed reference readers do not take the raw-text fallback
`docs/hld/04-opc-and-packaging.md:173`

The sentence names `w:aliases` and an unqualified `w:pStyle` among the readers that "read a value they cannot decode ... as its raw text, and its first regeneration writes that text escaped once". Neither holds in every case.

- **`w:aliases`.** This element is not modelled. Its rank is 1, and `style_scalar_rank` excludes rank 1 (`crates/rdocx-oxml/src/styles.rs:1977-1979`). So no reader decodes it, and its source bytes are replayed verbatim on every save. Its regeneration never escapes anything. The A3 leg (`styles.rs`, `<w:aliases w:val="A&lt;B"/>` written unchanged) is consistent with verbatim replay, so it does not show a decode. The plan's Problem section also lists `w:aliases` among the `get_val_attr` scalars, which the code does not bear out. The HLD now repeats that claim.
- **Numbering level `w:pStyle`.** `CT_Lvl` reads `w:lvl/w:pStyle` through `typed_leaf_value` (`crates/rdocx-oxml/src/numbering.rs:3334`, `:3460`). That reader propagates the decode error with `?` (`numbering.rs:788-790`), so an undecodable value refuses the numbering part. The plan classes it as an unchanged R1 reader (Readers table, "numbering `w:pStyle` (`numbering.rs:774-794`)"). The HLD sentence's unqualified `w:pStyle` therefore promises a fallback there that the code refuses.

The fix is documentation only, and there are two ways to make it:
- Drop `w:aliases` from the list, or state that it is preserved verbatim. Qualify `w:pStyle` as the paragraph property reference, and add the numbering level `w:pStyle` to the readers that refuse as before.
- Alternatively, state the fallback by mechanism: "the readers that go through the repaired `w:rFonts`, `w:val` and style scalar reads".

This is the same invariant as pass 2 and 3 S3, now failing on new inputs, so the ID is retained.

## Nitpicks

- N1, `crates/rdocx-oxml/src/text.rs:1016`: carried. For a namespace URI holding a referenced tab, the Plan and Record root-merge paths can write different bytes.
- N2, `crates/rdocx-oxml/src/text.rs:5495`: carried. A re-recorded `w:fldSimple` rewrites a literal tab in `w:instr` as `&#9;`.
- N5, `crates/rpptx/tests/integration.rs:18121`: carried. The `xmlns:x` sub-leg is reached only on fixed.
- N6, `crates/rdocx/tests/integration_test.rs:38353`: carried. The rich mail merge public route is not exercised.
- N7, `crates/rdocx/src/redaction.rs:1177`: carried. Neither these arms nor the facade namespace sites have a discriminating leg.

## Not found

- **The rest of the sentence.** The `w:style` element refusal, the comment reader and fragment closure refusals, and the font, `w:val`, style name, `w:basedOn`, `w:next`, `w:link`, `w:rStyle`, `w:tblStyle`, caption and description fallbacks are all accurate against source.
- **Product and test code.** Nothing changed since pass 2, so the earlier conclusions stand.
