# F-X335, all aspects, pass 1

**Reviewed**: the uncommitted worker diff in `rdocx-s961-f-x335-claude`, branch `work/f-x335-claude`, claim Base 910eddaa. 5 files, 550 insertions and 74 deletions: `crates/rdocx-html/src/markdown.rs` (241 lines changed), `crates/rdocx-html/src/lib.rs` (8), `crates/rdocx/tests/regression_test.rs` (365), `docs/hld/10-bindings-spec.md` (8) and `docs/hld/14-development-backlog.md` (2). `git diff --binary 910eddaa` in the worker hashes to sha256 20cc0aefd9f3896c6060e3610eb359306968d38fb3f53049a3b4748650053aa7, the hash the INT gave. The worker HEAD is 910eddaa and its status shows only those 5 files. `markdown.rs` hashes to 07ccb427 and is byte-identical (`cmp`) to the approved prototype `DESIGN/r3/probes/markdown.fix.rs`. The Base `markdown.rs` is cba56df8, the plan's pinned predecessor.

**Verdict**: 2 defects, 1 smell, 4 nitpicks

Line numbers below are in the worker tree with the diff applied. `DESIGN/` is `~/rdocx-temp-custody-20261112/s961-f335-design-1/` and `IMPL/` is `~/rdocx-temp-custody-20261112/s961-f335-impl-1/`.

## How this pass ran

Two exports under `/private/tmp/s961-f335-mic1-*`, made by `git archive 910eddaa`. The fix export had the worker diff applied with `git apply` (the applied diff hashed to 20cc0aef and the fix `markdown.rs` to 07ccb427). The base export did not. Each export had its own `CARGO_TARGET_DIR`. Toolchain 1.97.1, `--locked --offline --jobs 2`, `RUST_MIN_STACK=8388608`.

A throwaway example in each export, never in a tracked tree, built one document per corpus. It created the template through `Document::new()`, a heading, a bullet item, a numbered item, a `Quote` paragraph and a footnote, then took each template paragraph's `w:pPr`. It wrapped every case in one of seven block contexts: a plain paragraph, a `Heading1` paragraph, a bullet item, a numbered item, a `Quote` paragraph, a one-paragraph table cell or a two-paragraph table cell. Sentinel paragraphs separated the cases. The body was swapped in through `OpcPackage`, the same way the body test does it. The probe wrote the Markdown with `Document::to_markdown` and split it at the sentinels. It read each case with pinned pulldown-cmark 0.13.6 under `ENABLE_TABLES | ENABLE_STRIKETHROUGH`, counting `<strong>`, `<em>` and `<del>` inline HTML as the body test does. A Python judge read the same Markdown with cmark-gfm through the `cmarkgfm` 2025.10.22 binding, which reports 0.29.0.gfm.13, with `CMARK_OPT_UNSAFE` and the `table` and `strikethrough` extensions. The wheels have no copy under the custody tree, and the writer's `/private/tmp/s961-f335-impl-wheels` is gone. They were copied from `/private/tmp/s961-f337-r2-wheels` into a scratch venv. The copies hash to the values in `IMPL/logs/wheel.sha256`: cmarkgfm 974eb8a6, cffi 661c298b, pycparser a076f3f4. Both readings were compared with the document's visible characters, each carrying its bold, italic and strikethrough marks.

Inline items, chosen at random: text runs, runs marked `w:rtl` holding Hebrew and Arabic, complex fields, simple fields, hyperlinks, empty hyperlinks, content controls, tracked insertions, line breaks, text and a break in one run, page breaks, tabs, `w:sym` symbols and footnote references. Each item took one of the 8 mark sets, plain weighted double.

- **Basic corpus**, seed 335, 14,000 cases spread evenly over the seven contexts. Text came from ASCII letters, digits and punctuation, `|`, `#`, Hebrew, Arabic letters and the Arabic comma, guillemets and `€`. The fix fails **0 in pulldown-cmark and 0 in cmark-gfm**. The base fails 2032 and 2500. 5452 outputs change and no case regresses.
- **Exotic corpus**, seed 9335, 7000 cases, the same alphabet plus U+24B6, U+24D0, U+1F130, U+2028, U+2029, U+0085, U+00A0, U+3001, U+00B4 and U+02C2. The fix fails 58 in pulldown-cmark and 1157 in cmark-gfm. The base fails 610 and 1828. **98 cases read correctly on base and fail on the fix.** Every fix failure and every regression contains U+2028, U+2029 or U+0085, or one of the circled or squared letters. That is D1 and D2. No failure falls outside those two classes.
- **Targeted corpus**, 413 cases. Line breaks inside headings and cells, where `one_line` turns the break into `<br>` after `render_inline` judged it as whitespace, for bold, italic, both and strikethrough with letter and punctuation neighbours: 0 failures. Hyperlink text with punctuation or marked text on both sides, where the link brackets stand beside the delimiters: 0 failures. The C14 shapes, a hyperlink holding only an empty complex field and one holding only an empty insertion, between italic, bold, bold italic and strikethrough `a` and `b`: 0 failures. The circled-letter and Unicode-whitespace cases: 27 failures, equal on base, belonging to D1 and D2.

Recorded results, consumed without rerunning and checked against their logs and assertions. The regression binary is very large and the machine load averaged 60 to 75 during this pass.

- RED: `IMPL/logs/red-body.log`, 5 passed and 1 failed, 2457 of 9284 cases lose emphasis, equal to the plan. GREEN: `IMPL/logs/green-body.log` 6 passed, `green-rdocx-html.log` 15, 9 and 1 passed.
- Mutants: `IMPL/logs/mutants-table.md`. Counts equal the plan's Test matrix. K8 survives as planned (Q-F335-4). K16 survives both `rdocx-html` and the body test (`IMPL/logs/mutants/K16-body.log`, 1 passed, `K16-html.log`, 17, 9 and 1 passed). It is killed only by the custody space l sweep. See S1.
- Sweeps: `IMPL/logs/space-run.log`. Final 0 failing in both validators in spaces a, b, r, s, e, g, l and r, with the predecessor witness RED in all eight.
- Controls 26, 43 and 129 passed, fmt and strict clippy clean, 7 sample `.md` byte-identical, hash harness 49 entries match (`IMPL/logs/gates-run.log`, `samples-compare.log`, `hash-harness.log`).
- `python3 scripts/prose_check.py`, run read-only in the worker during this pass: 0 violations. The added Markdown lines hold no em-dash, en-dash or semicolon.

Contract checks:

- The body test block equals `DESIGN/r4/probes/body-test-block.rs` (abe3cec8) except for its leading blank line. The `lib.rs` hunk equals `DESIGN/r3/probes/f335-rdocx-html-lib.diff` (81947547) apart from the diff header. The A3 regression line equals the one-line change in `f335-body-test.diff`.
- The HLD 10 sentence at `docs/hld/10-bindings-spec.md:5273-5279` and both HLD 14 edits at `docs/hld/14-development-backlog.md:9608` match the plan's HLD impact word for word. Canonical `sprint/s96.1` at 049d7aad still holds the old HLD 14 sentence. Its changes since 910eddaa touch `regression_test.rs` only in `fx202_paired_distinct_siblings_three_branches_and_unequal_runs` and HLD 14 only in other entries, so the worker hunks do not conflict.
- The writer deviations hold. The HLD 14 edit is word for word. The export-only body copy and the RED dump copy are untracked, and K4 and K15 were cross-checked through the real binary (`IMPL/logs/real-body-run.log`). The binding leg is Q-F335-2.

## Defects

### D1, characters Rust counts as whitespace but cmark-gfm does not lose emphasis, and the `_` rung adds new losses
`crates/rdocx-html/src/markdown.rs:1453`

`Flank::of` reads every `char::is_whitespace` character as `Flank::Whitespace`. Rust's White_Space set includes U+000B, U+0085, U+2028 and U+2029. cmark-gfm 0.29.0.gfm.13 counts only space, tab, LF, FF, CR and the Zs characters as whitespace, and reads those four as ordinary characters. `render_inline` also trims cores with Rust's `trim`, so these characters always land in a gap, right beside a delimiter. The writer then judges an opener after them, or a closer before them, as if it stood next to whitespace. cmark-gfm reads it next to a letter.

Observed through `Document::to_markdown` on the fix, plain paragraphs:

| Document | Fix writes | cmark-gfm reads |
|---|---|---|
| plain `a` U+2028, bold `&` | `a **&**` | literal `**`, no bold |
| bold `&`, plain U+2029 `a` | `**&** a` | literal `**`, no bold |
| plain U+0085, italic `&#` | `\x85*&#*` | literal `*`, no italic |
| bold `a`, bold simple field `b`, plain U+2028 `c`, the story's own shape | `**a**__b__ c` | `__` literal, `b` not bold |
| italic `x`, italic simple field `y`, plain U+2028 `a` | `*x*_y_ a` | `_` literal, `y` not italic |
| bold strikethrough `€`, strikethrough U+0085 `˂` | `<del>__€__\x85˂</del>` | `__` literal, `€` not bold |

The last row is a regression. The base writes `<del><strong>€</strong>\x85˂</del>`, which reads correctly in both validators. The new `_` rung chooses `__` because it judges U+0085 as whitespace, which leaves the `__` closer both-flanking in cmark-gfm, and a both-flanking `_` cannot close before a letter. In the exotic corpus this class gives 95 of the 98 regressions and nearly all of the fix's 1157 cmark-gfm failures, in all seven contexts. pulldown-cmark reads these characters as whitespace and passes them, so the importer is unaffected, but the story promises the whitespace neighbour class under both pinned validators (`docs/hld/14-development-backlog.md:9608`, plan A1 and Q-F335-2). The fault predates the story in `Flank::of`, but the story's acceptance claim covers it, and the diff now adds losses that did not exist on the base.

Suggested fix: in `Flank::of`, read U+000B, U+0085, U+2028 and U+2029 both ways, `&[Flank::Whitespace, Flank::Other]`, matching the existing "read both ways" rule for symbols. Add those characters to the body test's random tokens, or add a named leg such as `a` U+2028 then bold `&`, so a revert is caught.

### D2, alphabetic symbols such as circled letters lose emphasis in the importer's own parser
`crates/rdocx-html/src/markdown.rs:1454`

`Flank::of` reads every `char::is_alphanumeric` character as `Flank::Other` only. Circled and squared Latin letters, U+24B6 to U+24E9, U+1F130 to U+1F149, U+1F150 to U+1F169 and U+1F170 to U+1F189, are Alphabetic but carry general category So. CommonMark 0.31.2 counts So as Unicode punctuation, and pulldown-cmark 0.13.6, the importer's parser, follows it. cmark-gfm 0.29 does not. The doc comment above, at `markdown.rs:1448-1449`, says Unicode symbols on which CommonMark versions differ are read both ways, and this branch defeats that for these symbols.

Observed through `Document::to_markdown`, same bytes on base and fix:

| Document | Written | pulldown-cmark reads |
|---|---|---|
| plain `a`, bold `Ⓐ`, plain `a` | `a**Ⓐ**a` | literal `**`, no bold |
| plain `a`, italic `ⓐ`, plain `a` | `a*ⓐ*a` | literal `*` |
| plain `a`, bold italic `🄰`, plain `a` | `a***🄰***a` | literal `***` |

All 9 targeted combinations fail in pulldown-cmark and pass in cmark-gfm, so `Document::from_markdown` drops the mark and keeps the asterisks as text. The exotic corpus adds 3 pulldown-cmark regressions where the fix writes Markdown that base wrote as HTML. Case 218 (heading) moves from `~~<em>\*</em><strong>ⓐ</strong>b~~` to `<del>_\*_**ⓐ**b</del>`, and case 840 (paragraph) from `<strong>\**ⓐ´*</strong>` to `***\**ⓐ´***`. The story promises the alphanumeric and punctuation neighbour classes under pulldown-cmark (plan A1). The text inside the span is itself the neighbour of its delimiters.

Suggested fix: read the So alphabetic ranges above both ways, `&[Flank::Punctuation, Flank::Other]`, ahead of the `is_alphanumeric` arm, and add `Ⓐ` to the body test's random tokens or as a named leg. If the INT would rather not widen F-X335, register an S96.1 F-ID that covers D1 and D2 together, since both live in the same three lines.

## Smells

### S1, no committed test kills K16, the rule 5 empty-piece check
`crates/rdocx/tests/regression_test.rs:404797`

The rule 5 boundary drops a hyperlink segment when every one of its pieces is empty (`crates/rdocx-html/src/markdown.rs:792`). K16 narrows that to a segment with no piece at all, and it passes both `rdocx-html` and the body test (`IMPL/logs/mutants/K16-body.log`, `K16-html.log`). Only the custody space l sweep kills it (21,597 and 26,061). The body leg named "hyperlink with an empty field" uses a self-closing `<w:fldSimple w:instr=" AUTHOR "/>` (`:404798`). The plan's Evidence method says that leg leaves the hyperlink with no run, so it exercises the no-piece path and never the empty-piece path that C14 names. The sweeps are rerun only at the final sprint gate, from custody, so a later revert of `all(|(text, _)| text.is_empty())` would pass CI. This pass's probe confirms the fix handles the C14 shapes: a hyperlink holding only an empty complex field (`fldChar` begin, `instrText`, separate, end) and one holding only an empty `w:ins` run, between marked `a` and `b`, read correctly in both validators.

Suggested fix: add a leg to the body test's owner-boundary loop with a hyperlink holding only an empty complex field, or an empty insertion run. Its marked `a` and `b` then give `*a*_b_`, which K16 would write as `*a**b*`. Rerun K16 against it.

## Nitpicks

- `crates/rdocx-html/src/markdown.rs:1246-1247`, the `render_inline` doc still says a span whose delimiters would read as literal "is written as an HTML element". The ladder now tries `_` first, as the `Span` doc at `:1207-1209` says.
- `crates/rdocx-html/src/markdown.rs:1249`, "An empty piece is a physical field or break boundary". `collect_paragraph_text` now also puts one at content control, insertion, smart tag, custom XML and empty-hyperlink boundaries.
- `crates/rdocx-html/src/markdown.rs:1479`, `let character = delimiter_character;` only renames the function, and `delimiter_character` (`:1428`) sits beside the `Span::delimiter` method (`:1222`). As a `Span` method called directly, it would put both spellings of a span in one place.
- `crates/rdocx/tests/regression_test.rs:404936-404944`, the A12 pin compares only the concatenated bold text with `"a"`. It would also pass if the importer kept bold on the second `a` instead of the first, or dropped the first `a`'s italic. Asserting each run's text, bold and italic would pin "the first `a` only" as A12 states it.

## Not found

- **Correctness of the flanking rules**: the `_` intraword rules, the close and reopen rule and the narrowed carry rule each read correctly over the 14,000-case basic corpus in all seven contexts, with mixed bold, italic and strikethrough nesting. Nothing found outside D1 and D2.
- **Rule 5 boundary**: empty hyperlinks at a paragraph's start and end, between a plain and a link segment, between two links to one URL, and holding a symbol, footnote reference, empty field or empty insertion. All read correctly. The segment `pop` cannot remove the first segment, because it requires `current_link.is_some()`, so the three `expect` calls cannot fire.
- **Block contexts**: headings with `<br>` from `one_line`, list item trimming, quote prefixes, cell pipe escaping and two-paragraph cells joined by a space. No emphasis loss outside D1 and D2. Footnote bodies are not written by the Markdown writer, so only footnote references were exercised.
- **Panics**: `hard[boundary + at]` stays below `cores.len()`, and every span's `close` is set before any escalation reads it.
- **Timing**: escalation is forward-only and rechecks are bounded by span length, as the plan's Timing section states. No quadratic path was found.
- **Product equals prototype**: byte-identical to 07ccb427.
- **HLD**: the HLD 10 and HLD 14 text equals the plan's HLD impact.
- **Structure**: `Form` is a private enum replacing a boolean with three states. No new trait, generic, module, file or flag.
- **Prose**: no em-dash, en-dash or prose semicolon in the added Markdown. `prose_check` reports 0 violations.
- **Import trade**: A12's exact form `***a***<strong>a</strong>a` is written and asserted, and the pin matches today's importer (2 `dropped raw Markdown HTML` diagnostics).
