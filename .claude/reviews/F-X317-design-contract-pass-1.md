# F-X317 design contract review, pass 1

Independent review of the draft `F-X317-design.md` in this directory (sha256 dc8c05fa, pinned at a8380ff1). Reviewed on canonical `sprint/s96.1` at 96e42fe3 under AGENTS.md "Review tasks" and `.claude/commands/design.md`, "Design validation before approval" and "Contract closure pass". No build was run. Binding decisions: Q-S961-INT-26 (the INT handles the defect) and Q-S961-INT-13 (round trip with decimal character references).

Citations of the form `draft:N` are lines of the draft under review.

## Pin check

`git diff --stat a8380ff1 96e42fe3` touches only `.claude/plans/F-X314-design.md` (INT clarification 2, appended at its line 691). Every product, test and HLD pin in the draft holds at HEAD. Confirmed by reading:

- `crates/rpptx/src/lib.rs:8816-8848` `set_theme_name`, replace path at `:8823`, insert splice at `:8834`, no-op at `:8839-8841`, staged check at `:8845`.
- `crates/rpptx/src/lib.rs:16556-16577` `patch_theme_attribute`, escape at `:16572`, early return at `:16569-16571`. Its only callers are `:8823`, `:8894` (`set_theme_color`, six hex digits from `:8892`) and `:8971` (`set_theme_font`, after the refusals at `:8940-8947`). Neither sibling can pass a tab, LF or CR, so neither changes a byte.
- `crates/rpptx/src/lib.rs:4334` (`themes` always empty), `:5880`, `:6295-6301`, so `CT_OfficeStyleSheet::to_xml` (`crates/oxml-drawing/src/theme.rs:555`) is unreachable in rpptx.
- `crates/oxml-drawing/src/theme.rs:1362-1375` and `crates/rpptx/src/lib.rs:15818-15820` normalize on read.
- `crates/rpptx-oxml/src/timing.rs:4352-4367`: hexadecimal references, no `>` escape, quote-specific. The rejection reasons in draft:74 are accurate.
- `crates/oxml-opc/src/relationship.rs:1107-1115`, the F-X312 body the draft copies.
- `crates/rpptx-py/src/slide.rs:1952-1980`, `crates/rpptx-py/python/rpptx/_rpptx.pyi:1508-1517`, `crates/rpptx-py/tests/test_documented_examples.py:10258-10275`, `crates/rpptx/src/lib.rs:35714-35775`.
- No `set_theme_name` caller in `crates/rpptx-wasm` or `crates/rpptx-cli`. No existing `escape_attribute_value` in `rpptx`, `rpptx-oxml` or `rpptx-py`, so the proposed name does not collide.
- `scripts/hash_harness.py:42-48` and `:319-330` run only the rdocx example and hash Word parts, PNG and PDF entries. The "unchanged" hash claim holds.

The prototype diff `logs/f317-proto.diff` matches draft:55-68 apart from the declared rename. Byte stability holds: `quick_xml::escape::escape` emits tab, LF and CR only where the input held them, and none of `&#9;`, `&#10;`, `&#13;` contains a later replacement target, so every other character keeps its predecessor bytes. `logs/f317-base-run1.log` and `logs/f317-proto-run1.log` confirm every observation in draft:22 and the A6 columns, including `line 3, column 2` to `line 2, column 87`. The existing theme lib tests pass on the prototype (4 passed, `logs/f317-proto-existing-rpptx-lib.log`).

The declared refusal position delta (draft:88, draft:138) is a direct consequence of writing a reference instead of a line break. Class, atomicity and message shape are unchanged. It needs no user decision, and declaring it as an expected predecessor RED is correct.

## Defects

**D1, draft:129 with draft:133-134. The root tag extraction rule contradicts the A1 fixture.** The acceptance preamble reads the root start tag "from `:theme ` to the first `>`". A1 rewrites the root "as in the fx211c test", whose opening is `<a:theme xmlns:a=".." xmlns:x='urn:foreign' x:keep='a > b' x:name='shadow' name='Before'>` (`crates/rpptx/src/lib.rs:35726-35729`). The first `>` is inside `x:keep`, so the extracted tag ends before `name` on that fixture, on both the replace leg and the insert leg built from it. On those legs the byte assertion compares two identical truncated prefixes and is vacuous on predecessor, prototype and every mutant. The single-quote promise ("keeping the source quote", draft:111, draft:133, and the "A1's single-quote leg" proof in Risk routing, draft:191) is then proven by nothing, because a writer that rewrites the attribute with double quotes still reads back exactly. The probe never hit this because `probe_f317.rs` `root_head` ran only on the default root and a hand-made `name='Before'` root without `x:keep`. W6 stays discriminated, but only on the default root legs. Fix: locate the root start tag with `theme_source_owner(.., &["theme"])` and one `NsReader` event, as the fx211c test does at `lib.rs:35719-35724`, or compare the whole theme part to an expected built by `replacen` or by insertion as at `lib.rs:35736-35753`. State which fixture each A1 and A2 leg uses.

**D2, draft:80-83, draft:123, draft:125, draft:203. The single-helper rule is not executable for every integration order and binds no F-X314 actor.** The structural rules do call for one function: two identical private bodies in `crates/rpptx/src/lib.rs` add a place to look without reducing a case (CLAUDE.md, "Structural rules"). The draft is right to state one shared private function, and its name `escape_attribute_value` is free in rpptx. The enforcement has three gaps.

1. The branches key on "integrated at the F-X317 claim Base" and on "F-X317 integrates first". If F-X314 integrates after the F-X317 claim but before F-X317 integrates, neither branch applies, and the merge silently carries two bodies. The F-X314 helper is today an uncommitted edit in its running worktree (`rdocx-s961-f-x314-claude/crates/rpptx/src/lib.rs:21396`, callers at `:21449` and `:21451`), so this ordering is live.
2. In the F-X317-first branch the obligation falls on F-X314's diff, but nothing reaches the F-X314 worker. Its plan asks only for "a private escaper in that file" (`.claude/plans/F-X314-design.md:683`), which its existing helper already satisfies. `.claude/commands/design.md` "Contract closure pass" step 5 requires naming affected running workers and a revision acknowledgment in `/implement-feature`. "The INT records it in the F-X314 integration note" happens after the duplicate is prepared, and `/integrate-feature` does not resolve semantic conflicts on its own. No textual conflict will flag it, because the two edits sit about 4,800 lines apart.
3. No checklist item or acceptance check proves "defined once" (draft:214) after the second integration.

Fix: key the rule on integration order alone. Whichever story prepares second renames or reuses before `/complete-feature --prepare`, rechecked at its prepare and integrate steps. Add a mechanical post-integration check, for example that `crates/rpptx/src/lib.rs` holds exactly one `.replace('\t', "&#9;")`. Record the obligation where the F-X314 worker reads it, as an INT clarification in `.claude/plans/F-X314-design.md` or its handoff, and name F-X314 as an affected running worker.

## Smells

**S1, draft:138 (A6). The fixture is unpinned while the columns are fixture-specific.** `(2, 81)` and `(2, 87)` hold only for the unmodified default root (`name` the last attribute, value starting at column 80) and for that root with `name` removed in place. On the fx211c fixture that A1 also names, the value starts further right and both columns differ. An implementer who loops A6 over A1's fixtures gets a false RED. Fix: name the default root and the default root with `name` removed as the only A6 fixtures.

**S2, draft:139 (A7). The Python control's expected class is deferred to the predecessor run, though source answers it.** `rpptx_to_pyerr` maps `rpptx::Error::Package(_)` to `PackageError` (`crates/rpptx-py/src/lib.rs:117-128`), and the existing test at `crates/rpptx-py/tests/test_documented_examples.py:12891-12892` asserts the same class with `U+0001` in the message. "Verify facts before asking for choices" in design.md asks for answerable facts to be resolved from primary sources. Fix: state `pytest.raises(rpptx.PackageError)` with `U+0001` and `/ppt/theme/theme1.xml` in the message, deck bytes unchanged, and keep the predecessor run as confirmation.

## Nitpicks

**N1, draft:185. HLD 06 wording and placement.** "Other theme attribute edits use the same escaping" is broader than the change. `apply_theme` writes inherited namespace and compatibility attributes onto copied scheme roots with plain `quick_xml::escape::escape` (`crates/rpptx/src/lib.rs:15991-16003`), which a reader could count as a theme attribute edit. Name `set_theme_color` and `set_theme_font`. The host paragraph (`docs/hld/06-presentationml-model.md:1580-1586`) is about theme application and master import and ends on slide layout mapping, so put the sentence after its first sentence rather than at its end.

**N2, draft:82 against draft:171-178. The rename branch cites F-X314's A12 rpptx leg as coverage, but the Test plan never runs it.** Add `cargo test -p rpptx --test integration custom_property_names` to the local scoped rows for that branch, in its own target.

**N3, draft:44, draft:144, draft:220. Decision provenance.** The decimal spelling is attributed to "the backlog" and to F-X312. Cite Q-S961-INT-13 as the binding decision and Q-S961-INT-26 as the routing in the Open questions row.

## Items checked with no finding

- Python `Theme.name` route: unchanged binding and stub, setter reaches `set_theme_name` (`slide.rs:1967-1969`). The test placement directly after `test_fx211c_theme_name_is_live_and_preserves_source_parts` is correct, and A7 is RED on the predecessor through public API.
- Rust test placement in `write_tests` after the fx211c test, with `#[cfg(feature = "default-template")]`, and its predecessor compilability through existing private helpers.
- Discrimination of A1 to A8 and W1 to W6, apart from D1: W1 fails the LF, CR and CRLF reads, W2 the insert reads, W3 the replace reads, W4 the CRLF read (`A\nB`), W5 the A3 byte pins for `Plain Name`, W6 the default root written values. A3, A4, A5, the `A\u{1}B` leg of A6 and A8 are true controls, GREEN on both runs.
- HLD 10 sentence (`docs/hld/10-bindings-spec.md:1362-1364`), HLD 04 "none", HLD 14 "none".
- Risk routing rows: parser or serialiser, public API, PyO3 bindings and shared semantic behaviour, each with its check. The new private function triggers no structural row.
- Semver: no public item, output change only for inputs that could not round-trip before.

## Verdict

Not approvable as drafted: 2 Defects, 2 Smells, 3 Nitpicks. The product change, escaper choice, byte stability, refusal delta, Python route and hash claim are sound and verified at HEAD. D1 (a vacuous tag pin on the single-quote fixture) and D2 (the single-helper rule leaves one integration order and the running F-X314 worker unbound) need a revision before approval.
