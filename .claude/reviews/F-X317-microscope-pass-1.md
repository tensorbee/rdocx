# F-X317, all aspects, pass 1

**Reviewed**: the uncommitted working diff of `/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x317-claude` (branch `work/f-x317-claude`, Base 5120d47c). 4 files, +470/-3: `crates/rpptx/src/lib.rs` (+419/-2), `crates/rpptx-py/tests/test_documented_examples.py` (+47), `docs/hld/06-presentationml-model.md` (+3), `docs/hld/10-bindings-spec.md` (+3/-1). `git diff` is byte-identical to the frozen `F-X317.patch` in custody (`cmp` clean, both sha256 c80486ee9bddda4c6136d17291d920b27f40bf0024b5d56b681710235f39a72e). The worker `lib.rs` is sha256 6825ae6f, the sha every fixed-source log records. F-X317 is `in-progress` (`docs/sprints/CURRENT_SPRINT.md:57`).
**Contract**: `.claude/plans/F-X317-design.md` (approved, byte-identical to the custody copy `F-X317-design.at-impl.md`), design contract passes 1 and 2, and F-X314's `escape_attribute_value`.
**Verdict**: 0 defects, 0 smells, 3 nitpicks

No build was run. Every check below was discharged by reading source and the recorded evidence in `~/rdocx-temp-custody-20261112/s961-f317-impl-1`.

## Defects

None.

## Smells

None.

## Nitpicks

- `crates/rpptx/src/lib.rs:21392-21395`, the helper's `//` comment still describes the rule as the one "`oxml_core` custom property writing follows". After this diff it also governs `patch_theme_attribute` (`:16572`) and the insert splice (`:8834`). The comment is accurate as provenance and the fx317 test pins the theme bytes, so a future custom-property-only edit would be caught. Pass 2 N4 graded it the same way. This is the writer's declared deviation 3.
- `crates/rpptx/src/lib.rs:35891-35899` and `:35976-35981`, the A3 "other parts" leg compares `OpcPackage::parts`, which excludes `[Content_Types].xml` and every `.rels` entry (`crates/oxml-opc/src/package.rs:759-761`). The plan's A3 says "every part other than the theme part". The fx211c test uses the same scope (`lib.rs:35775-35779`), and the Python test compares every ZIP entry for the default and nameless roots (`test_documented_examples.py:10309-10313`), so only F3 and F4 relationship and content type bytes go unpinned. No mechanism in `set_theme_name` reaches them.
- `.claude/plans/F-X317-design.md:191`, the plan asks for each mutant in its own export and target, and the writer ran them in place in the worker target. This is declared deviation 1. The evidence holds: each `logs/mutant-W*.log` records a distinct mutated `lib.rs` sha256 and a `Compiling rpptx` line, every mutant's failing legs differ in the pattern its edit predicts (a stale binary could not produce that), and `logs/mutants-run.txt` records the restore at 6825ae6f followed by a 5-passed run in `logs/rust-fixed-theme-post-mutants.log`.

## Challenges and what discharged them

**Exact written forms, replace and insert.** The diff changes exactly two call sites, `lib.rs:8834` (insert) and `:16572` (`patch_theme_attribute`), both to the existing `escape_attribute_value` (`:21396-21401`). The test's expected parts are built from literal written strings (`FX317_WHITESPACE`, `lib.rs:35791-35798`) through `fx317_expected` (`:35876-35889`), which never calls the product helper. `logs/legs.json` `rust-fixed-green` has A1 48/48 and A2 48/48 passing, live part, saved part, live name and reopened name for all six names on F1 to F4. Base RED (`rust-base-red`) fails all 96. The fixture insertion offset is `owner.start + opening.len() - 1` and is never found by searching for `>` (`:35870`), as the plan requires.

**Single-quoted F3.** The F3 opening is the fx211c one with `x:keep='a > b' x:name='shadow' name='Before'` (`:35849-35856`). `fx317_expected` replaces `name='Before'` with `name='{written}'`, keeping the single quote. Raw key matching in `set_theme_name` (`:8822`) and `patch_theme_attribute` (`:16566`) is on the qualified key, so `x:name` is not selected. The control `A "q" & <n> 'x'` writes `&apos;` inside the single quotes and passes on F3. W6 fails `F3 "A\tB" live part` with `name='A&#x9;B'` against `name='A&#9;B'` (`logs/mutant-W6.log`), so F3 discriminates the spelling.

**Byte equality of every other part.** The whole theme part is compared, so every byte outside the value is pinned on all four fixtures, including the root's `x:keep` and `x:name`. Other parts are compared as in the second nitpick. Live and reopened re-set legs compare the whole `to_bytes()` output. The Python leg asserts the ZIP name list is unchanged and that only `ppt/theme/` entries differ. W5 (`&#32;`) fails the 24 control part legs and A5's font part (`legs.json`), so the byte pins discriminate a widened escaper.

**Opened-spelling no-op.** `patch_theme_attribute` compares the decoded and normalized source value (`theme_source_owner`, `lib.rs:15817-15823`) with the input before escaping (`:16569-16571`). A4 (`:36012-36085`) pins `name="a&#9;b&#x9;c&#10;d"`: read `a\tb\tc\nd`, saved part byte-equal, re-set unchanged, and after `set_theme_color` the whole part equals the source with only `accent1` changed, so the opened `&#x9;` is kept. A literal tab reads `a b` and setting `a b` leaves the bytes. Green on Base and fixed, as the plan says.

**Siblings.** `patch_theme_attribute` has exactly three callers (`:8823`, `:8894`, `:8971`). `set_theme_color` passes six hex digits (`:8892`). `set_theme_font` refuses non-XML characters and every `char::is_control` before the patch (`:8940-8947`), which covers tab, LF, CR and U+0085, and the helper changes no other character. A5 (`:36087-36148`) pins both refusal messages, unchanged bytes, `val="112233"` and `typeface="Carlito &amp; &lt;Co&gt;"` as whole-part bytes, green on Base and fixed. No other path reaches the helper's theme callers. `rpptx-py` reaches them only through `set_theme_name` (`crates/rpptx-py/src/slide.rs:1968`), and `themes` is always empty (`lib.rs:4334`), so `CT_OfficeStyleSheet::to_xml` stays unreachable.

**A6 line and column.** In the bundled `crates/rpptx/assets/default.pptx`, line 2 of `ppt/theme/theme1.xml` puts the `name` value at column 80, checked here by extracting the entry. `A\u{1}B` puts U+0001 at column 81. `A&#10;B` is 7 characters, so `A\nB\u{1}` puts it at column 87. On Base the literal LF moves it to line 3, column 2. F2 inserts ` name="` at the same offset, so the value starts at column 80 there too. The test matches the variant `Error::Package(OpcError::InvalidXmlCharacter { .. })` and the full `to_string()` (`:36150-36193`). `legs.json` shows `A6 u0001` 6/6 on Base and fixed and `A6 lf-then-u0001` 4 failing on Base, 0 fixed. W2 fails only the F2 legs, W3 only F1. That shows each fixture reaches its own path.

**Python A7.** `test_fx317_theme_name_keeps_tab_line_feed_and_carriage_return` (`test_documented_examples.py:10278-10322`) sits directly after the fx211c test, as the plan places it. It checks `theme.name == master.theme.name == name`, the written root attribute, ZIP name stability, `ppt/theme/`-only changes, reopen and re-assignment byte stability on the default and nameless roots, and a `rpptx.PackageError` control with unchanged bytes. `logs/pytest-exits.json` records exit 1 on the Base wheel (dfdf3251, extension `01a669f7`) with `'A B' == 'A\tB'` at `:10307`, and exit 0 on the fixed wheel (56fd6912, extension `e12bbf64`), each from its own venv. The fixed wheel was built from the worker at lib.rs 6825ae6f (`logs/build-fixed.log`). The A7 per-leg probe (`logs/a7-legs-{base,fixed}.log`) shows all 12 legs reading `A B`, `A  B` or ` AB ` on Base and exact on fixed, with the control message `/ppt/theme/theme1.xml holds U+0001 at line 2, column 81` on both.

**One escaper body.** In the worker `lib.rs`, `fn escape_attribute_value` appears once (`:21396`), `.replace('\t', "&#9;")` once (`:21398`), and no other `&#9;`, `&#10;`, `&#13;`, `&#x9;`, `&#xA;` or `&#xD;` appears in product code. The calls are `:8834`, `:16572`, `:21449` and `:21451`, the four the plan names. `escape_custom_property_attribute` is absent. The diff does not touch the helper body. The other `escape_attribute_value` in the workspace is a different private function in `crates/rdocx/src/redaction.rs:1169`.

**RED provenance.** The Base export is 5120d47c plus `TESTS-ONLY.patch`. Applying that patch's `lib.rs` hunk to `git show 5120d47c:crates/rpptx/src/lib.rs` gives sha256 94f52eb9, the sha every Base log records. The `+` lines of `TESTS-ONLY.patch` equal the final patch's `+` lines minus the two product lines and the HLD lines, so RED and GREEN ran the same tests.

**Shared helper control.** F-X314's `custom_property_names_keep_whitespace_through_presentation_save` passes on Base and fixed (`logs/rust-{base,fixed}-custom-property-names.log`). The existing fx209 and fx211c theme tests pass on both.

**Mutants.** Every mutant RED is as the plan's Test plan row predicts (`legs.json`). W1 fails LF, CR and CRLF on all four fixtures. W2 fails A2 and the F2 refusal leg. W3 fails A1 and the F1 refusal leg. W4 fails only CRLF. W5 fails the space-bearing controls and the font part. W6 fails 24 A1 and 24 A2 part legs on F1 to F4. Declared deviation 2, that W6 passes the name-read legs, is correct behaviour and not a gap: `&#x9;` decodes to the same character, so only the whole-part comparison can reject it. The plan's row says W6 is RED "through the whole-part comparison", which is what the log shows.

**Callers whose bytes change.** Only names holding tab, LF or CR change bytes, on the two theme name paths. `set_theme_color` and `set_theme_font` cannot reach the changed characters. Custom property callers already used this helper. The hash harness manifests for Base and fixed are identical, 49 entries (`logs/harness-manifest-comparison.json`).

**HLD.** The HLD 06 sentence (`docs/hld/06-presentationml-model.md:1581-1583`) and the HLD 10 sentence (`docs/hld/10-bindings-spec.md:1364-1365`) match the plan's HLD impact text and placement. HLD 04 and 14 are unchanged, as planned.

## Not found

- **correctness**: no wrong logic in the two call sites. Escaping runs after the no-op comparison, which compares decoded values, so a CRLF input is written `&#13;&#10;` and re-setting it is a no-op.
- **contract**: no behaviour beyond the plan. No new function, signature, binding, stub or error mapping.
- **panics**: no product `unwrap`, indexing or arithmetic added. The test's diff window slice (`lib.rs:35928-35931`) is bounded by the shorter slice length.
- **ooxml**: no element, child order, prefix or `capture_element` subtree touched. Only attribute value bytes change, and the source quote is kept on the replace path.
- **tests**: the gate fails on revert (Base RED in A1, A2, A6 and Python) and on each of W1 to W6.
- **structure**: no trait, generic, wrapper, feature flag, file or module added. The single private helper is reused.
- **Excluded**: other `quick_xml::escape::escape` attribute writers in `lib.rs` (`:15993`, `:16001`, `:16119`, `:19618`, `:19719`) write namespace URIs, compatibility tokens and allocated relationship targets for other stories, and none writes a theme name.
