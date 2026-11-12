# F-X314, design contract, pass 2

**Reviewed**: `/private/tmp/s961-f314-design-1/F-X314-design.md`, revision 4, sha256 566cf6e1a524c1a1c6f47903df9c68601b920d4281e66245dce342b67af47110, 661 lines, pinned at 3a81fd2e. I also read the edit script `scripts/apply_rev4.py` listing, the new probes `probe_d1_fallback.py`, `probe_epub_edge.py` and `scan_samples_all_parts.py`, and their logs. Source was read at canonical `sprint/s96.1` 3a81fd2e.

**Reviewer**: independent design contract reviewer, pass 2. I did not write the plan. No builds were run. One read-only Python probe ran against the F-X313 fixed venv `/private/tmp/s961-f313-impl-1/venv-fixed` from the session scratchpad.

**Verdict**: not yet approvable. Every pass 1 finding is closed except one residual of D1. Pass 2 finds 3 new defects, 0 smells and 3 nitpicks, all small and local:
- The fallback reader does not keep the non-UTF-8 behaviour it claims to keep.
- A5's extended theme control cannot pass as specified.
- Mutant M16's normalization variant is not discriminated.

The INT D1 decision is otherwise implemented exactly. `attribute_text` falls back on `quick_xml::Error::Escape` only, returns the raw bytes unchanged, cannot grow a value, and reaches a fixed point after one regeneration.

## Pass 1 findings

| ID | Status | Evidence in revision 4 |
|---|---|---|
| D1 | Closed for the open refusal, residual open as P2-D1 | `attribute_text` (design lines 237-255) keeps raw text on `Error::Escape`. That error covers `UnrecognizedEntity`, `UnterminatedEntity`, `InvalidCharRef` and `TooManyNestedEntities` (`quick-xml-0.41.0/src/escape.rs:47-60`), and no other error class falls back. The theme read uses `.ok()` (design line 262), so it keeps today's `None` for non-UTF-8. `table.rs:633-637` tolerance is kept. `w:jc w:val="&nbsp;"` still reads `None` (`logs/d1-fallback-x313fixed-be586de6.txt`). The no-double-escape and fixed-point argument (design lines 273-278) is sound. The writer output E(v) always decodes back to v, and the fallback applies only to bytes rdocx did not write. The non-UTF-8 claim at design lines 253-255 is false, see P2-D1 |
| D2 | Closed | `resolved_element_attribute` is untouched (design lines 264-271, 513). `word_value_text` serves only `word_value_attributes` (`crates/rdocx/src/field.rs:6696-6722`) and `word_value_edits` (`:7133-7176`). The other `w:val` callers are not style or font values compared with the model: `:6782` is a style `numPr/numId` and `:14086` a content control id. The id, `storeItemID`, `instr` and anchor callers (`:7376`, `:7410`, `:7476`, `:7514`, `:8968`, `:9095`) stay R2. `w:instr` therefore stays R2 in both layers |
| D3 | Closed | A9 adds the literal `T<TAB>1` tab leg (design line 457). The predecessor log shows the inserted destination keeping the literal tab bytes in `w:pStyle` (`logs/d1-fallback-x313fixed-be586de6.txt`, `[tab id]`). That indicates that source bytes reach `prune_document_fragment_dependencies` (`field.rs:5537-5562`), so M14 should be RED. The row's stop rule covers the opposite case without weakening it |
| D4 | Closed | `custom_properties.rs:156` is excluded (design lines 201, 349, 516). A12 now checks that an `xmlns:x` declaration survives byte for byte |
| D5 | Closed, with a new defect in A5, see P2-D2 | The Problem, Readers, Consumers, risk routing and Q-S961-INT-24 rows now say that the legacy `Theme::from_xml` has no production caller. The control `shared_theme_adapter_matches_the_legacy_theme_projection` (`crates/rdocx-oxml/src/theme.rs:312`) is named and extended |
| D6 | Closed | The inventory gains `set_document_variable`, `set_compatibility_setting` and the building block routes (design lines 109-111). The glossary splices form a family (design line 195), and the glossary R2 reader is listed (design line 130). `settings.rs:3044` `w:uri` is reclassified, giving 89 free-string sites. I checked the remaining six "ns" rows of the tuple TSV (`content_control.rs:491`, `glossary.rs:398`, `properties.rs:677`, `text.rs:9750`, `:10581`, `:22122`). Each builds `xmlns` or `xmlns:{prefix}` names, so 89 is right |
| S1 | Closed | `scan_samples_all_parts.py` covers all parts: 94 parts, 6621 attribute values, 0 hits, after a baseline equality check (`logs/samples-scan-all-parts.txt`). That matches my pass 1 rescan. The final gate evidence (design lines 603-608) is three same-host observations and does not depend on the host-red PDF and PNG entries |
| S2 | Closed | Pins are re-recited at 3a81fd2e. I spot-checked `test_core.py:15390` and `:15543`, the HLD 10 F-X313 sentence ending "already do." at `:1837`, and `document.rs` shifted by 8 |
| S3 | Closed | A16 (c) to (e) state the leading-space ODT refusal, the ODT `validate_xml_value` refusal (`crates/rdocx/src/odt.rs:1839-1849`) and the EPUB style id refusal (`crates/rdocx/src/epub.rs:4194-4196`). Each comes with its fresh control, class, message and atomicity, and the probe logs show those fresh refusals today |
| S4 | Closed, with a nitpick | `xml_escape_attribute` is removed, and all 16 callers are listed (`field.rs:8742` to `:30150`, matching `grep`). See P2-N2 for the one test-module caller |
| N1 | Closed | The facade helper is renamed `escape_word_attribute` (design line 322) |
| N2 | Closed | HLD 04 is cited as lines 147 to 158 |
| N3 | Closed | M9 names the content control leg |
| N4 | Closed | A13 lists `Style.linked_style` |

## Defects

**P2-D1. `attribute_text` and `word_value_text` change the non-UTF-8 failure, contrary to design lines 253-255 and the INT's instruction.**
`attribute_text` calls `decoded_and_normalized_value` first. Its decoder runs `std::str::from_utf8` but converts the failure into `EncodingError::Utf8` and then `quick_xml::Error::Encoding` (`quick-xml-0.41.0/src/encoding.rs:123-131`, `src/events/attributes.rs:263-267`, `src/errors.rs:250-256`). That error reaches the `Err(error) => Err(error.into())` arm and becomes `OxmlError::Xml`, not today's `OxmlError::Utf8` (`crates/oxml-core/src/error.rs:7-8`, `:25-26`).

Predecessor probe: a run `w:rFonts w:ascii="F\xffX"` refuses with `XmlError` "OXML parsing error: UTF-8 error: invalid utf-8 sequence of 1 bytes from index 1". With the plan's code, the same open would refuse with "OXML parsing error: XML error: cannot decode input using UTF-8: invalid utf-8 sequence ..." (`encoding.rs:56`). The refusal itself is kept, but its message changes. So "fails exactly as today, through `from_utf8`" and "No other error class exists on this path" are false.

`word_value_text` (design line 271) specifies only the `Escape` mapping. Today a non-UTF-8 value at those two sites returns `Error::Other("invalid XML attribute value: {error}")` (`field.rs:14212-14213`).

Fix: run `std::str::from_utf8(&attribute.value)?` first in both functions, mapped as today, then decode. Add a non-UTF-8 control leg to A4 and to A9.

**P2-D2. A5's extended control cannot pass with the theme it names.**
A5 (design line 453) extends `shared_theme_adapter_matches_the_legacy_theme_projection` "with the same theme". That theme has a major typeface `a&nbsp;b`, and the control compares the legacy projection with `Theme::from(&CT_OfficeStyleSheet::from_xml(..))`. The shared parser reads `typeface` through `decoded_attr`, which propagates the decode error with `?` (`crates/oxml-drawing/src/theme.rs:929-939`, `:1362-1369`). `CT_OfficeStyleSheet::from_xml` therefore fails on that theme, and the comparison cannot run. Production swallows that failure with `.ok()` and falls back to another theme (`crates/rdocx/src/document.rs:54144-54148`). Fix: use a reference-only theme, for example minor `R&amp;D`, for the extended control, and keep `a&nbsp;b` in the legacy-only test `theme_latin_typeface_decodes_references`.

**P2-D3. Mutant M16's second variant is not discriminated.**
M16 (design line 568) says the fallback returns "the raw text with literal whitespace normalized". All fallback legs in A3, A4, A9 and A13 `ws_fallback` use `a&nbsp;b`, `a&b`, `x&nbsp;y` and `m&nbsp;n`. None holds a literal tab, LF or CR, so a normalizing fallback passes them unchanged. Add a fallback value holding a literal tab, such as `a&b<TAB>c`. Expected: raw read `a&b\tc`, first regeneration `a&amp;b&#9;c`, then stable. That pins the "no normalization" clause at design line 253.

## Smells

None.

## Nitpicks

**P2-N1.** Design line 271 says that `word_value_text` returns "the same `Error::Other`" as today. The prefix is the same, but the inner `EscapeError` can differ.
- `quick_xml::escape::unescape` stops at the next `&` or `;` (`escape.rs:276-303`), and attribute normalization searches for `;` only (`escape.rs:766-807`).
- So for a value such as `a&b&c;`, today's message is an unterminated entity, while the new one is "unrecognized entity `b&c`".
- Both still refuse, and the A9 case `x&nbsp;y` gives identical text (range `2..6` on both paths).
- The sentence should say "the same class and prefix".

**P2-N2.** The S4 caller list includes `field.rs:23905`, which is inside `mod tests` (`field.rs:23764-27324`, `issue289_simple`). That is a test fixture helper, not a facade site. Separately, the product caller `field.rs:29680-29681` keeps a `.replace('\r', "&#13;")` that becomes a no-op after `escape_word_attribute`. It can be dropped in the same edit.

**P2-N3.** Design line 307 says `push_attribute_value` "is the only new crate-private entry point". But `attribute_text` is `pub(crate)` (design line 242), and the glossary splices in `glossary.rs` need `append_escaped_attribute` from `text.rs` (design line 316). The signature listing at design line 301 shows it private.

## Verified facts

- **quick-xml 0.41.0 error enum** (`src/errors.rs:192-209`): `Escape` is distinct from `Encoding`, so the fallback arm cannot catch a UTF-8 failure. No crate enables the `encoding` feature (`Cargo.toml:92`, no `features` on any `quick-xml` dependency).
- **Fallback stability.** For a fallback model string v, every attribute writer emits markup escapes and decimal references only, so the written bytes decode cleanly to v. The `write_style_string` raw-keep comparison stays symmetric, because both sides call `get_word_attr` (`crates/rdocx-oxml/src/styles.rs:2407-2415`, `:2436-2450`). An unchanged scalar holding `a&nbsp;b` therefore keeps its source bytes.
- **`&#0;` takes the fallback.** `parse_number` returns `IllegalCharacter` (`escape.rs:2349-2360`), which surfaces as `InvalidCharRef`.
- **`word_value_text` scope.** `word_value_attributes` and `word_value_edits` are the only two `resolved_element_attribute` users that compare style values with the model. `prune_document_fragment_dependencies` (`field.rs:6593-6690`) feeds them the fragment source or model XML.
- **Native routes exist as cited.** `set_document_variable` (`document.rs:48134`) and `set_compatibility_setting` (`:48173`) write through `settings.rs:3028-3048`. `create_building_block` (`building_block.rs:474`) writes through `glossary.rs:1612-1615`.
- **A16 fresh controls refuse today.** Leading space and U+0001 font at ODT export, and U+0001 style id at EPUB export (`logs/d1-fallback-x313fixed-be586de6.txt`, `logs/epub-edge-x313fixed-be586de6.txt`).
- **Size.** L remains honest. The added Native rows, the fallback and `word_value_text` add tests and mutants but no new structure: no new module, trait, generic, file or public item.
- **`apply_tint_shade` is still untouched.**

## Not completed

- No build, test, mutant, hash harness or wheel run. In particular, M14's RED on the A9 tab leg is inferred from the predecessor byte evidence, not observed.
- The 285 `FieldXmlStart` call-site count was not recounted.
- Not every Consumers row line was reopened at 3a81fd2e. Only those named above were.
