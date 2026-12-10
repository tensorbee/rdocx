# F-X317, Preserve tab, line feed and carriage return in PowerPoint theme names

**Status**: completed
**Sprint**: S96.1
**Size**: S
**Depends on**: F-X312, F-X314
**Test gate**: regression

Approved by the claude INT on 2026-11-12 after design contract passes 1 (`.claude/reviews/F-X317-design-contract-pass-1.md`, 2 defects, 2 smells, 3 nitpicks) and 2 (`-pass-2.md`, 0 defects, 0 smells, 3 nitpicks). Revision 2 (sha256 0a762a4d) is pinned at 96e42fe3. Pass 2 nitpicks applied here: N4, the claim check compares the function body and not its comment. N5, the Consumer map and Risk routing name the whole theme part, and only anchors after F-X314's insertion move. N6, the HLD 14 dependency edit lands in this approval commit. Claim waits for F-X314 to be done or covered by a provider checkpoint.

Draft revision 1 of 2026-11-12, written under `/design F-X317 --draft`. The user directed the INT to handle candidate C2 (Q-S961-INT-26), registered at a8380ff1 (`docs/hld/14-development-backlog.md:9419-9427`). The reproduction is `~/rdocx-temp-custody-20261112/s961-candidate-bugs-1` (`REPORT.md`, `probe_c2.rs`, `run3_c2.log`, `run4_c2.log`, `run6_c2_elementtree.log`), run on an export of b7592a36.

Pins: canonical `sprint/s96.1` at a8380ff1. Every line cited below was read at a8380ff1. Design evidence lives in `~/rdocx-temp-custody-20261112/s961-f316-f317-design-1` (called `DESIGN` below). Two `git archive a8380ff1` exports were built read-only under `/private/tmp/s961-f316-f317-design-export/{base,proto}` with targets under `/private/tmp/s961-f316-f317-design-target/{base,proto}`, toolchain 1.97.1, `--locked --offline --jobs 2`, `RUST_MIN_STACK=8388608`. `base` is the predecessor with a probe test added. `proto` adds the product change this plan specifies (`DESIGN/logs/f317-proto.diff`). The probe is `DESIGN/probes/probe_f317.rs`, with logs `DESIGN/logs/f317-base-run1.log` and `f317-proto-run1.log`. The existing rpptx theme tests on the prototype are in `DESIGN/logs/f317-proto-existing-rpptx-lib.log`. The prototype is evidence only. No wheel was built, so the Python rows are by source and are confirmed by the predecessor run in the checklist.

Draft revision 2 of 2026-11-12 answers design contract pass 1 (`F-X317-design-contract-pass-1.md` in this directory, 2 defects, 2 smells, 3 nitpicks) by finding ID. Revision 1 is kept as `F-X317-design.rev1.md` (sha256 dc8c05fa). D1: A1 and A2 compare the whole theme part with an expected part built as the fx211c test builds it, and each leg names its fixture, so the single-quote leg proves the source quote and catches W6. D2, under the INT decision of 2026-11-12: F-X314 renames its rpptx helper to the private `escape_attribute_value` before it integrates, F-X317 depends on F-X314 as well as F-X312, is claimed after F-X314 integrates, reuses that helper and adds no body, and a post-integration check proves exactly one body exists in the file. S1: A6 names its two fixtures. S2: A7 pins `PackageError`. N1: the HLD 06 sentence names `set_theme_name` only and follows the paragraph's first sentence. N2: F-X314's A12 rpptx leg is a Test plan control. N3: Q-S961-INT-13 and Q-S961-INT-26 are cited. Pins rechecked at 96e42fe3, where only `.claude/plans/F-X314-design.md` changed since a8380ff1, so every product, test and HLD pin holds.

## Problem

`Presentation::set_theme_name(&mut self, master_index: usize, name: &str) -> Result<()>` (`crates/rpptx/src/lib.rs:8816-8848`) edits the theme root `name` attribute on two paths:

- Replace, when the root has `name`: `patch_theme_attribute(source, &owner, "name", name)?` (`:8823`). `patch_theme_attribute` (`:16556-16577`) splices `quick_xml::escape::escape(value)` (`:16572`) over the source value bytes.
- Insert, when the root has no `name`: `format!(" name=\"{}\"", quick_xml::escape::escape(name))` (`:8834`), spliced before the end of the root start tag.

quick-xml 0.41.0 `escape` replaces only `<`, `>`, `&`, `'` and `"`, as F-X312 recorded (`.claude/plans/F-X312-design.md:18`). A tab, line feed or carriage return is written literally. Every reader applies XML 1.0 attribute value normalization: the theme reader `decoded_attr` (`crates/oxml-drawing/src/theme.rs:1362-1375`) and the edit owner scan `theme_source_owner` (`crates/rpptx/src/lib.rs:15776-15866`, `decoded_and_normalized_value` at `:15818-15820`). So the name reads back with a space at once, after save and reopen, and in ElementTree.

Observed at a8380ff1 on the predecessor export (`DESIGN/logs/f317-base-run1.log`), on both paths and on a root whose `name` is single-quoted: `A\tB`, `A\nB`, `A\rB` and `A\r\nB` read `A B` live and after reopen, `A\t\tB` reads `A  B`, `\tAB\t` reads ` AB `. The saved root holds the literal characters. `Plain Name`, `A  B`, the empty name and `A "q" & <n> 'x'` round-trip exactly, the last written `A &quot;q&quot; &amp; &lt;n&gt; &apos;x&apos;`. `A\u{1}B` is refused with `/ppt/theme/theme1.xml holds U+0001 at line 2, column 81, a character XML 1.0 cannot carry` and the deck unchanged. That is `Error::Package(OpcError::InvalidXmlCharacter { .. })` (`lib.rs:831-832`, `crates/oxml-opc/src/error.rs:34-44`), raised by the staged package check inside `commit_owned_parts` (`:8845`).

## Writer and reader inventory

| Surface | Path | At a8380ff1 | Disposition |
|---|---|---|---|
| `Presentation::set_theme_name`, root has `name` | `patch_theme_attribute` (`:8823`, `:16572`) | Literal whitespace, reads a space | **F-X317** |
| `Presentation::set_theme_name`, root has no `name` | Insert splice (`:8834`) | Same | **F-X317** |
| Python `Theme.name` setter | `PyTheme::set_name` (`crates/rpptx-py/src/slide.rs:1957-1980`) clones the presentation and calls `set_theme_name` (`:1967-1969`), then `saves_as`, `prepare_owners` and `publish_owners` | Same, by source | **F-X317**, no binding change |
| `Presentation::set_theme_color` | `patch_theme_attribute(.., "val", &value)` (`:8894`) with `value` formatted as six hex digits (`:8892`) | Never holds whitespace | Shares the fixed helper, no byte change |
| `Presentation::set_theme_font` | Refuses a non-XML character (`:8940-8941`) and any `char::is_control` (`:8942-8947`) before `patch_theme_attribute(.., "typeface", ..)` (`:8971`) | Tab, LF and CR refused with `edit theme font failed: typeface contains a control character` | Refusal unchanged. Shares the fixed helper, reached only by refusal-free typefaces |
| Theme application `apply_theme` | Splices the three source schemes into the destination theme (`:8427-8445`) and keeps the destination root | Not a name writer | Unchanged |
| `CT_OfficeStyleSheet::to_xml` (`crates/oxml-drawing/src/theme.rs:543-564`), `push_attribute(("name", name))` at `:555` | Reached in rpptx only through `ThemeRecord` with `dirty` set (`lib.rs:6295-6301`, `:5880`). `themes` is always empty (`:4334`) | Unreachable in rpptx | Unchanged, recorded |
| Readers: `Presentation::theme` (`:8984`), Python `Theme.name` getter (`slide.rs:1952-1955`), `rpptx-cli` `inspect --json` (`crates/rpptx-cli/src/commands.rs:1324-1336`) | Model value from `decoded_attr` | Gain the exact value. No reader changes | Unchanged code |
| Opened theme whose `name` is spelled with references | Read decodes, an unchanged save keeps the bytes, setting the same value is a no-op (`patch_theme_attribute` returns the source when `original == value`, `:16569-16571`), `set_theme_color` keeps the name bytes | Correct today | Unchanged, control |
| Opened theme whose `name` holds a literal tab | Reads a space, setting `a b` is a no-op | Correct XML today | Unchanged, control |

No WASM route sets a theme name (`grep -rn set_theme_name crates/rpptx-wasm crates/rpptx-cli` finds nothing).

## Spec reference

- `docs/hld/06-presentationml-model.md`, the part table row "`/ppt/theme/themeN.xml` | `CT_OfficeStyleSheet` | one per master" (`:26`), and the theme paragraph at lines 1580 to 1586.
- `docs/hld/04-opc-and-packaging.md`, the relationship attribute value paragraph at lines 602 to 612, which records the decimal reference rule Q-S961-INT-13 chose for F-X312 and this story follows.
- `docs/hld/10-bindings-spec.md`, "Checked presentation surfaces", "`Theme.name` reads and updates the owned theme root." (`:1362-1364`).
- `docs/hld/14-development-backlog.md` at a8380ff1, F-X317, lines 9419 to 9427.
- W3C XML 1.0 Fifth Edition, section 3.3.3 Attribute-Value Normalization and section 2.11 End-of-Line Handling.

## Approach

### The change

Two call sites in `crates/rpptx/src/lib.rs` call the private helper F-X314 provides in the same file:

```rust
/// Escapes one attribute value. Tab, line feed and carriage return become
/// character references, because attribute value normalization on read
/// turns each literal one into a space.
fn escape_attribute_value(value: &str) -> String {
    quick_xml::escape::escape(value)
        .replace('\t', "&#9;")
        .replace('\n', "&#10;")
        .replace('\r', "&#13;")
}
```

- `patch_theme_attribute`: `let escaped = escape_attribute_value(value);` in place of `quick_xml::escape::escape(value)` (`:16572`).
- `set_theme_name` insert path: `format!(" name=\"{}\"", escape_attribute_value(name))` (`:8834`).

F-X317 adds no function. The body shown is the one F-X314 adds for its custom property patch writer (its worktree helper `escape_custom_property_attribute`, `rdocx-s961-f-x314-claude/crates/rpptx/src/lib.rs:21396`, callers `:21449` and `:21451`), which the INT asked F-X314's writer on 2026-11-12 to rename to `escape_attribute_value` with the body unchanged before it integrates. It is the body of F-X312's `escape_relationship_value` (`crates/oxml-opc/src/relationship.rs:1107-1115`), the decimal spelling Q-S961-INT-13 chose. A CRLF becomes `&#13;&#10;`. A space stays a literal space. Every other character is written exactly as today, because the markup escape runs first, it emits tab, LF and CR only where the input held them, and none of `&#9;`, `&#10;` and `&#13;` contains a later replacement target. The prototype applied the same edit with a local copy named `escape_theme_attribute` (`DESIGN/logs/f317-proto.diff`). Its body is identical, so the prototype observations hold for the reused helper.

### Why not the timing escaper or a shared crate item

`rpptx-oxml` already has a private `escaped_attribute(value, quote)` (`crates/rpptx-oxml/src/timing.rs:4352-4367`). It writes hexadecimal references (`&#x9;`, `&#xA;`, `&#xD;`), does not escape `>`, and escapes only the quote character it is given. Reusing it would change the bytes written today for `>` and for the other quote, which the story forbids, and would need a new public item across crates. The private helper in `rpptx` keeps every other byte, uses the decimal spelling, and adds no crate edge or public item. The same pattern already appears in `rpptx-oxml` (`namespace.rs:306-310`, `presentation.rs:228-231`, `connector.rs:1028-1031`).

### One helper in the file

`patch_theme_attribute` serves `set_theme_name`, `set_theme_color` and `set_theme_font`. Escaping inside it gives one rule for every attribute it patches. `set_theme_color` writes six hex digits and `set_theme_font` refuses tab, line feed and carriage return before reaching it (`:8940-8947`), so neither writes a different byte, and `set_theme_font`'s refusal and message are unchanged (observed in `DESIGN/logs/f317-proto-run1.log`, `F317 font`).

Two identical private bodies in one file would be two places to look for one rule (CLAUDE.md, "Structural rules"). The INT decision fixes the order: F-X314 integrates first with the helper named `escape_attribute_value`, and F-X317 is claimed after that. The rule is checked three times:

- At the F-X317 claim Base: `grep -c "fn escape_attribute_value" crates/rpptx/src/lib.rs` is 1, `grep -c "fn escape_custom_property_attribute" crates/rpptx/src/lib.rs` is 0, and the function body (excluding its doc comment) equals the body of the block above. Otherwise the claim stops for the INT.
- At `/complete-feature --prepare` and again after `/integrate-feature`: in `crates/rpptx/src/lib.rs`, `grep -c "fn escape_attribute_value"` is 1 and `grep -cF ".replace('\\t', \"&#9;\")"` is 1, so exactly one copy of the body exists. Its callers are exactly F-X314's two custom property sites and F-X317's two theme sites (`grep -n "escape_attribute_value(" crates/rpptx/src/lib.rs` lists four calls and the definition).
- The INT records the result in the F-X317 handoff.

### Unchanged

- Readers keep XML 1.0 normalization. A literal tab in an opened name still reads as a space.
- The non-XML character refusal stays where it is, in `commit_owned_parts` (`:8845`), with its class, `Error::Package(OpcError::InvalidXmlCharacter)`, and its atomicity. Its line and column describe the written XML, so for a name that holds a line feed before the refused character the position changes: `A\nB\u{1}` reports `line 3, column 2` on the predecessor and `line 2, column 87` on the prototype, because the line feed is now a reference. `A\u{1}B` keeps `line 2, column 81`.
- The no-op rule: setting the value an attribute already decodes to returns before any write (`:16569-16571`, `:8839-8841`).
- No signature, binding, stub or error mapping changes. `_rpptx.pyi` (`crates/rpptx-py/python/rpptx/_rpptx.pyi:1508-1517`) keeps `name: str | None` with a `str` setter.

### Semver

`rpptx` gains no public item and changes no signature. `set_theme_name` and Python `Theme.name` change their output only for a name holding a tab, line feed or carriage return, which no reader could read back before. That is a patch-level fix in the `rpptx` family. No other crate changes.

## Consumer map

| Rule | Entry points and outputs | Shared provider and caller policy | Lifecycle stages compared |
|---|---|---|---|
| A theme name holding tab, LF or CR round-trips | `Presentation::set_theme_name` replace and insert paths, Python `Theme.name` setter | `escape_attribute_value` in `patch_theme_attribute` and the insert splice | Live `theme(0).name`, saved root bytes, reopen, Python getter |
| Every other byte unchanged | Same, with names without the three characters, and every other part | Same helper, markup escape unchanged | Whole theme part bytes, other part bytes |
| No-op and opened spellings | Opened `&#9;`, `&#x9;`, `&#10;` names, literal tab names, re-setting the same value, `set_theme_color` after | Early returns in `patch_theme_attribute` and `set_theme_name` | Saved bytes before and after |
| Sibling writers unchanged | `set_theme_color`, `set_theme_font` | Same helper, font refusal first | Bytes and refusal message |
| Non-XML refusal unchanged in class | `A\u{1}B` and `A\nB\u{1}` | `commit_owned_parts`, `OpcError::InvalidXmlCharacter` | Error text, deck bytes |

## Behavior contracts and evidence

| Surface or placement | Exact behavior and boundary examples | Primary source identity and location | Local discriminator or pending evidence |
|---|---|---|---|
| `set_theme_name(&mut self, master_index: usize, name: &str) -> Result<()>`, replace path, double-quoted source | `A\tB` writes `name="A&#9;B"`, `A\nB` `A&#10;B`, `A\rB` `A&#13;B`, `A\r\nB` `A&#13;&#10;B`, `A\t\tB` `A&#9;&#9;B`, `\tAB\t` `&#9;AB&#9;`. Live and reopened names equal the input | `lib.rs:8823`, `:16572` | A1, observed on the prototype |
| Replace path, single-quoted source F3 `name='Before'` beside `x:keep='a > b'` | The source quote is kept: `name='A&#9;B'`, every other byte of the part unchanged | `:16572-16575` splices only the value bytes | A1, whole-part comparison |
| Insert path | Same written forms inside `name="..."` | `:8834` | A2 |
| Controls | `Plain Name`, `A  B`, the empty name and `A "q" & <n> 'x'` write exactly the predecessor bytes. Other parts are byte-identical. Re-setting the same value leaves bytes unchanged | Same | A3 |
| Opened spellings | `name="a&#9;b&#x9;c&#10;d"` reads `a\tb\tc\nd`, saves unchanged, stays unchanged after re-setting that value and after `set_theme_color(0, "accent1", RgbColor::new(1, 2, 3))`. A literal tab reads `a b`, and setting `a b` is a no-op | `:16569-16571`, `:8839-8841` | A4, GREEN on both |
| Siblings | `set_theme_font` with `A\tB` or `A\nB` refuses `edit theme font failed: typeface contains a control character`, with `A\u{1}B` `edit theme font failed: invalid value: theme typeface holds U+0001 at character 2, a character XML 1.0 cannot carry`, deck unchanged. `set_theme_color` writes `val="112233"` and `set_theme_font(0, false, "latin", "Carlito & <Co>")` writes `typeface="Carlito &amp; &lt;Co&gt;"` | `:8940-8947`, `:8892-8894` | A5, GREEN on both |
| Non-XML refusal | `A\u{1}B` refuses with `line 2, column 81` on both. `A\nB\u{1}` refuses with `line 2, column 87` on the fixed source, `line 3, column 2` on the predecessor. Deck unchanged in both | `:8845`, `crates/oxml-opc/src/error.rs:34-44` | A6 |
| Python `Theme.name` | Setter then getter, `master.theme.name`, saved theme part and reopen agree with the Native rows. Only `ppt/theme/` changes in the saved package | `slide.rs:1957-1980` | A7, by source until the predecessor wheel run |

## Dependency readiness

The registered backlog entry declares `**Depends on**: F-X312` (`docs/hld/14-development-backlog.md:9423` at a8380ff1). Under the INT decision of 2026-11-12 this plan depends on F-X312 and F-X314, and the INT edits the tracked HLD 14 entry in the same commit that approves this plan.

- **F-X312** is `done` (`docs/sprints/BACKLOG.md:894`, `docs/sprints/CURRENT_SPRINT.md:52`), integrated at 9232dd83 with its local provider checkpoint at 197309af. F-X317 relies on its decimal reference policy. It changes no F-X312 code. Met.
- **F-X314** is `in-progress` on `work/f-x314-claude`, about to integrate. F-X317 relies on its private `escape_attribute_value` in `crates/rpptx/src/lib.rs`, renamed from `escape_custom_property_attribute` at the INT's request with the body unchanged. F-X314 is the affected running worker for that rename. The INT asked its writer directly, and the rename changes no F-X314 contract or output. F-X317 cannot be claimed until F-X314 is integrated and `done` or covered by an approved dependency-prefix checkpoint. Approval of this plan does not mark either provider done.

Re-pin at the claim Base: `lib.rs:8816-8848`, `:16556-16577`, the fx211c test at `:35714-35775`, `slide.rs:1957-1980`, `test_documented_examples.py:10258-10275`, F-X314's `custom_property_names_keep_whitespace_through_presentation_save` in `crates/rpptx/tests/integration.rs`, and the three helper checks in One helper in the file. Only anchors after F-X314's insertion near line 21389 move, such as the fx211c test, so record the new anchors. F-X317's edits sit near 8834 and 16556, F-X314's near 21392, and neither moves the hash baseline.

## Acceptance criteria

`FX317_WHITESPACE` pairs each name with its written value: `A\tB` with `A&#9;B`, `A\nB` with `A&#10;B`, `A\rB` with `A&#13;B`, `A\r\nB` with `A&#13;&#10;B`, `A\t\tB` with `A&#9;&#9;B`, and `\tAB\t` with `&#9;AB&#9;`. `FX317_CONTROLS` pairs `Plain Name`, `A  B`, the empty name and `A "q" & <n> 'x'` with `Plain Name`, `A  B`, the empty value and `A &quot;q&quot; &amp; &lt;n&gt; &apos;x&apos;`. Every name is spelled with ASCII escapes.

Fixtures, each from `Presentation::new()` and its theme part `part = deck.theme_part_for_edit(0)`:

- **F1, default root.** The bundled theme, root `name="Office Theme"`, double-quoted and the root's last attribute.
- **F2, default root without `name`.** F1 with ` name="Office Theme"` removed from the root start tag in place.
- **F3, fx211c root with `name`.** The root start tag replaced as the fx211c test does (`lib.rs:35719-35733`), with `theme_source_owner(original, &["theme"])` and one `NsReader` event to find its end, by `<a:theme xmlns:a="{A_NS}" xmlns:x='urn:foreign' x:keep='a > b' x:name='shadow' name='Before'>`.
- **F4, fx211c root without `name`.** The same opening without ` name='Before'`.

Every A1 to A3 leg compares the whole saved theme part with an expected part built from the fixture's source bytes, as the fx211c test does (`lib.rs:35736-35753`): for F1 and F3, `replacen` of the source attribute (`name="Office Theme"` or `name='Before'`) by the same attribute in the same quote around the written value. For F2 and F4, the bytes ` name="{written}"` inserted before the root start tag's closing `>`, at `owner.start + opening.len() - 1` for F4 and at the matching offset for F2. No leg locates the tag by searching for `>`, because F3 and F4 hold `>` inside `x:keep`.

| ID | Input or setup | Expected observation or refusal | Consumers | Local test | Final gate or pending evidence |
|---|---|---|---|---|---|
| A1 | F1 and F3. `set_theme_name(0, name)` for each `FX317_WHITESPACE` name | Returns. The saved theme part equals the expected part, so F1 holds `name="{written}"` and F3 holds `name='{written}'` with `x:keep='a > b'` and `x:name='shadow'` unchanged. Live `theme(0).name` and the reopened name equal the input | Native replace | `fx317_theme_name_whitespace_round_trips_on_both_paths` in `crates/rpptx/src/lib.rs` `write_tests`, gated by `#[cfg(feature = "default-template")]`, directly after `fx211c_theme_name_edits_only_the_qualified_root_and_accepts_an_absent_name` (`:35714-35775`). Predecessor RED: the literal characters in the part and `A B`, `A  B`, ` AB ` reads. GREEN fixed | none |
| A2 | F2 and F4, then the same names | The saved theme part equals the expected part with ` name="{written}"` inserted, and the same reads | Native insert | Same test, same RED | none |
| A3 | F1 to F4 with `FX317_CONTROLS`, and every name in A1 and A2 | Controls write their predecessor bytes. Every part other than the theme part is byte-identical to the deck before the call. `Presentation::from_bytes(saved)` then the same `set_theme_name` gives the same saved bytes | Native | Same test. Controls GREEN on both. The byte pins discriminate W5 and W6 | none |
| A4 | Opened spellings as in Behavior contracts | As stated | Native | Same test, GREEN on both | none |
| A5 | `set_theme_font` and `set_theme_color` as in Behavior contracts | As stated | Native siblings | Same test, GREEN on both | none |
| A6 | `A\u{1}B` and `A\nB\u{1}` on F1 and F2 only, whose `name` value or insertion point starts at line 2, column 80. F3 and F4 shift the columns and are not A6 fixtures | `Err(Error::Package(OpcError::InvalidXmlCharacter { part, code_point: 1, line, column }))` with `part` `/ppt/theme/theme1.xml`, and `(line, column)` `(2, 81)` and `(2, 87)` respectively, so `to_string()` is `/ppt/theme/theme1.xml holds U+0001 at line 2, column 81, a character XML 1.0 cannot carry` and the same with `column 87`. Deck bytes unchanged | Native | Same test. `A\u{1}B` GREEN on both. `A\nB\u{1}` RED on the predecessor (`line 3, column 2`), the declared position change | none |
| A7 | Python: `Presentation()`, `theme = prs.slide_masters[0].theme`, each `FX317_WHITESPACE` name, on the default root and on a deck whose `ppt/theme/theme1.xml` root `name` was removed through `zipfile` before `Presentation.from_bytes`. Control `"A\x01B"` | `theme.name == master.theme.name == name`. The saved `ppt/theme/theme1.xml` holds `name="{written}"`, and only `ppt/theme/` entries differ from the bytes before the call. `Presentation.from_bytes(saved).slide_masters[0].theme.name == name`. Assigning the same name again keeps `prs.to_bytes()` unchanged. The control raises `rpptx.PackageError`, the class `rpptx_to_pyerr` gives `rpptx::Error::Package` (`crates/rpptx-py/src/lib.rs:117-128`), as `test_documented_examples.py:12891-12892` already asserts for `U+0001`. `str(error)` contains `U+0001` and `ppt/theme/theme1.xml`, and `prs.to_bytes()` is unchanged. The predecessor run confirms the class | Python installed | `test_fx317_theme_name_keeps_tab_line_feed_and_carriage_return` in `crates/rpptx-py/tests/test_documented_examples.py`, directly after `test_fx211c_theme_name_is_live_and_preserves_source_parts` (`:10258-10275`). Predecessor RED (`A B`), GREEN fixed | Final installed Python suite |
| A8 | Existing controls, Test plan | Unchanged | All | Named in Test plan | Final gate |

Semantic predecessor RED: A1, A2, the `A\nB\u{1}` leg of A6 and A7 fail on the predecessor through existing public API. A3, A4, A5, the `A\u{1}B` leg of A6 and A8 are controls. The Rust test uses only API present at a8380ff1 and the private helpers the fx211c test already uses (`theme_part_for_edit`, `required_part`, `theme_source_owner`), so it compiles on the predecessor. If a control differs from its stated value on the predecessor, stop and revise this plan.

Backlog promises: round-trip tab, LF and CR as decimal character references on both paths, the spelling Q-S961-INT-13 chose (A1, A2), every other byte unchanged (A3), non-XML characters still refused (A6), the Python `Theme.name` route (A7), existing carriers with predecessor RED and fixed GREEN (Test plan), independent review and its own labelled commit (checklist), harness unchanged (Hash harness), no new public API, file or module (Approach, Semver). The brief adds the shared `set_theme_font` refusal (A5) and the escaper choice (Approach).

## Test matrix

| Case | Modes or state combined | Expected difference or agreement | Wrong implementation rejected |
|---|---|---|---|
| C1 | Tab, LF, CR, CRLF, repeated and edge tabs, on replace with either quote and on insert | Exact reads, decimal references | W1 tab only, W2 replace path only, W3 insert path only, W4 CRLF as one `&#10;` |
| C2 | Names without the three characters, including markup and spaces | Predecessor bytes | W5 `&#32;` for a space, W6 hexadecimal references, a quote-specific escaper such as the timing one |
| C3 | Opened reference spellings, literal tab, re-set and sibling edits | Unchanged bytes and reads | A writer that rewrites an unchanged value or regenerates the root |
| C4 | `set_theme_font` and `set_theme_color` | Unchanged refusal and bytes | Removing the font refusal because the helper now escapes |
| C5 | Non-XML character alone and after a line feed | Refusal kept, position declared | A writer that drops or escapes the refused character |
| C6 | Native and Python | Same values | A binding-local workaround |

Omitted axes: other masters reach the same `theme_part_for_edit`. A theme shared by two masters is one part and one edit. WASM and CLI write no theme name.

## Rejected alternatives

- Refusing tab, LF and CR in theme names. The backlog selects round-trip, and XML 1.0 carries them.
- Reusing `rpptx-oxml`'s `escaped_attribute` (`timing.rs:4352`). Hexadecimal, does not escape `>`, quote-specific, and private to another crate (Why not the timing escaper).
- A public escape helper in `oxml-core` or `oxml-opc`. A new public item and crate edge for three replacements. F-X312 and F-X314 rejected the same.
- Escaping only at `set_theme_name`'s two sites and leaving `patch_theme_attribute` as is. The replace path goes through `patch_theme_attribute`, so the fix must be there or the value pre-escaped, and a pre-escaped value would be escaped twice.
- Changing `CT_OfficeStyleSheet::to_xml`. Unreachable in rpptx, and `oxml-drawing` is shared with the Word theme adapter.

## Test plan

| Timing | Category | Test | Asserts |
|---|---|---|---|
| local scoped | regression | New `fx317_theme_name_whitespace_round_trips_on_both_paths` in `crates/rpptx/src/lib.rs` `write_tests`, after the fx211c theme name test (`:35714-35775`) | A1 to A6 |
| local scoped | regression | Predecessor: export the claim Base with only the new tests added, own `CARGO_TARGET_DIR`, `RUST_MIN_STACK=8388608 cargo test --locked --offline -p rpptx --lib -- fx317_theme_name_whitespace --nocapture` | RED in A1, A2 and the `A\nB\u{1}` leg of A6 |
| local scoped | regression | Fixed source, same command in a new target | GREEN |
| local scoped | regression | New `test_fx317_theme_name_keeps_tab_line_feed_and_carriage_return` on a predecessor wheel built from the claim Base export in its own target, hash recorded, then on a fresh fixed wheel | Predecessor RED, the A7 control class recorded. Fixed GREEN |
| local scoped | regression | Mutants, each its own export of the fixed source and its own target, `cargo test -p rpptx --lib -- fx317_theme_name_whitespace`. W1 only `'\t'` replaced. W2 the insert path keeps `quick_xml::escape::escape`. W3 `patch_theme_attribute` keeps `quick_xml::escape::escape`. W4 the helper first replaces `"\r\n"` with `"\n"`. W5 the helper also replaces `' '` with `"&#32;"`. W6 hexadecimal references | W1 RED in the LF, CR and CRLF legs. W2 RED in A2. W3 RED in A1. W4 RED in the CRLF legs. W5 RED in A3's byte pins. W6 RED in every A1 and A2 leg, including F3's single-quoted value, through the whole-part comparison |
| local scoped | regression | F-X314's A12 rpptx leg as a control for the shared helper: `RUST_MIN_STACK=8388608 cargo test --locked --offline -p rpptx --test integration custom_property_names` on the claim Base and on the fixed source, each in its own target | GREEN on both, because F-X317 does not change the helper |
| local scoped | regression | The three helper checks in One helper in the file, at claim, at prepare and after integration | One definition, one body, four calls |
| local scoped | regression | Existing controls on predecessor and fixed: `RUST_MIN_STACK=8388608 cargo test -p rpptx --lib -- theme` (the fx211c theme name test and three fx209 theme tests, 4 passed on the prototype, `DESIGN/logs/f317-proto-existing-rpptx-lib.log`), Python `test_fx211c_theme_name_is_live_and_preserves_source_parts` | Unchanged |
| local scoped | risk rider | `cargo fmt --all --check`, `cargo check -p rpptx --all-targets`, `cargo clippy -p rpptx --all-targets -- -D warnings`, `python3 scripts/prose_check.py` | Pass |
| final sprint | risk rider | `/verify --full`, including the installed Python suite, the WASM check and step 10, Packaging | Pass, harness unchanged |

Test gate: regression.

## HLD impact

- `docs/hld/10-bindings-spec.md`, "Checked presentation surfaces", after "`Theme.name` reads and updates the owned theme root." (`:1362-1364`): "A name holding a tab, line feed or carriage return is written as `&#9;`, `&#10;` or `&#13;` and reads back exactly."
- `docs/hld/06-presentationml-model.md`, the theme paragraph at lines 1580 to 1586, directly after its first sentence "Theme application copies all three selected schemes and supported images.": "`Presentation::set_theme_name` replaces only the theme root `name` value, or inserts the attribute when absent, and writes a tab, line feed or carriage return as `&#9;`, `&#10;` or `&#13;`, so the name rereads exactly."
- `docs/hld/04-opc-and-packaging.md`: none. Its attribute paragraph (`:602-612`) is the relationship rule this story follows, and theme parts are a PresentationML concern.
- `docs/hld/14-development-backlog.md`, edited by the INT in the plan approval commit: the F-X317 dependency line becomes `**Depends on**: F-X312, F-X314`, and its last paragraph gains "Under Q-S961-INT-13 the approved contract writes tab, line feed and carriage return in the theme root `name` as decimal character references on the replace and insert paths and through the Python `Theme.name` setter. It reuses the single private `escape_attribute_value` that F-X314 adds to `crates/rpptx/src/lib.rs`, so F-X317 depends on F-X314 and is claimed after it integrates. The non-XML character refusal stays, and its reported line and column follow the written references."

## Risk routing

- **Any parser or serialiser** (`docs/hld/04-opc-and-packaging.md`, `docs/hld/06-presentationml-model.md`): only attribute value bytes change. No element, attribute order, prefix or `capture_element` subtree is involved. Preservation of every other byte is proven by A3's whole theme part and other-part equality, A1's single-quote leg and A4.
- **Public API of a published crate** (`docs/hld/10-bindings-spec.md`): no item or signature changes, output changes as Semver states. Final gate `/verify --full` step 10.
- **WASM or PyO3 bindings** (`docs/hld/10-bindings-spec.md`): no binding source changes, but the Python `Theme.name` route changes behaviour, so A7 runs on installed predecessor and fixed wheels. The sprint gate keeps `--exclude rdocx-py --exclude rpptx-py` for cargo tests and the WASM check.
- **Shared semantic behavior with multiple consumers**: one sample set across the replace and insert paths, the shared `patch_theme_attribute` siblings and Python (A1 to A7).
- Not triggered: no unit, layout, crate edge, trait, generic, module, file or flag. The helper is a private function in an existing file.

## Hash harness

Unchanged. `scripts/hash_harness.py` runs only the rdocx example `generate_all_samples` (`scripts/hash_harness.py:319-330`) and hashes Word parts, PNG and PDF entries (`:42-48`). No rpptx output is hashed, and no sample sets a theme name. Byte evidence for the changed route is A3.

## Implementation checklist

- [x] Confirm F-X314 is integrated and `done` or covered by an approved dependency-prefix checkpoint, and that the claim Base passes the helper checks in One helper in the file
- [x] Recheck the claim Base pins in Dependency readiness and record the moved anchors
- [x] Predecessor RED: the Rust test on a predecessor export and the Python test on a predecessor wheel, each in its own target, failure output and wheel hash recorded
- [x] Product: the two call sites in `crates/rpptx/src/lib.rs`, `patch_theme_attribute` and the insert splice, calling the existing `escape_attribute_value`. No new function
- [x] GREEN on the fixed source and a fresh fixed wheel, then W1 to W6, each in its own export and target
- [x] Existing controls and F-X314's `custom_property_names` rpptx leg, exits and counts from the runs
- [x] Helper checks at `/complete-feature --prepare` and after `/integrate-feature`: one definition, one body, four calls
- [x] HLD 10 and HLD 06 sentences
- [x] Independent `/microscope` review
- [x] Labelled behaviour commit `F-X317, round-trip tab, line feed and carriage return in theme names`, with `Tests,` and `Harness, unchanged` trailer lines

Checklist note, 2026-11-13, claude INT at batch integration: the items are implemented and evidenced in `~/rdocx-temp-custody-20261112/s961-f317-impl-1`. W1 to W6 ran in place against a saved fixed file in one target under the user's disk rule, each with its mutated sha and a verified restore, which the microscope accepted. The behaviour commit landed as 20fe1cd8 with the subject `F-X317, write theme name whitespace as decimal character references`. The helper checks after integration hold: one definition, one body and four calls. Final sprint checks stay pending.

## Contract closure

Every promised operation has an entry point and an A-ID: the replace path (A1), the insert path (A2), unchanged bytes (A3), opened spellings and no-ops (A4), the shared siblings including `set_theme_font`'s refusal (A5), the non-XML refusal (A6), Python `Theme.name` (A7) and existing behaviour (A8). Python has an explicit disposition, exposed through the unchanged setter, with an installed test. No cached projection, XML placement change or performance budget is involved. The helper is defined once in the file, by F-X314, and reused here, with the checks in One helper in the file. The plan stays a draft until independent review and INT approval.

## Open questions

| ID | Affected F-IDs and A-IDs | Decision and recommendation | Status and answer/source |
|---|---|---|---|
| Q-S961-INT-26 | F-X317 all | Route the theme name whitespace defect | Answered by the user on 2026-11-12, relayed by the claude INT: the INT handles it as its own story, registered as F-X317 at a8380ff1 |
| Q-S961-INT-13 | F-X317 A1 to A3, A7 | Contract for carriable whitespace in attribute values: exact round trip through decimal character references, as for relationship targets | Answered by the user on 2026-11-12 for F-X312, the binding decision F-X317 follows |
| INT D2 | F-X317 Approach, Dependency readiness, checklist | One helper in `crates/rpptx/src/lib.rs` | Decided by the claude INT on 2026-11-12, not a user question: F-X314 renames its helper to `escape_attribute_value` before integrating, F-X317 depends on F-X314, reuses the helper and checks that one body exists |
| none open | F-X317 | No product choice remains. The refusal position change in A6 follows from writing references and is declared | Not applicable |
