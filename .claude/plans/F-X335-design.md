# F-X335, Keep bold and italic markers next to punctuation working in Markdown conversion

**Status**: completed
**Sprint**: S96.1
**Size**: S
**Depends on**: F-X330
**Test gate**: regression

Draft revision 4 of 2026-11-14, written under `/design F-X335 --draft` for the claude INT. The story is `### F-X335` in `docs/hld/14-development-backlog.md:9600-9608`, intake `docs/sprints/CURRENT_SPRINT.md:352-354`, registered by the user under Q-S961-INT-46 from F-X330 microscope pass 2, nitpick 5. `DESIGN/` below is the custody directory `~/rdocx-temp-custody-20261112/s961-f335-design-1/`. Revision 1's runs are in `DESIGN/logs/` and `DESIGN/probes/`, revision 2's in `DESIGN/r2/`, revision 3's in `DESIGN/r3/`, revision 4's in `DESIGN/r4/logs/` and `DESIGN/r4/probes/`.

Revision 4 answers design contract pass 3 (`DESIGN/F-X335-design-contract-pass-3.md`, sha256 bed298bd, 0 defects, 1 smell, 3 nitpicks), which found no missing zero-width item and no link join that loses information. No product change. Revision 3 is kept as `DESIGN/F-X335-design.rev3.md` (sha256 debcd487), with its finding table for the empty-hyperlink defect and contract pass 2, revision 2 as `DESIGN/F-X335-design.rev2.md` (9a096c6b) and revision 1 as `DESIGN/F-X335-design.rev1.md` (cf93b0ec).

| Finding | Where answered | How |
|---|---|---|
| S1, the import trade | Semver, Evidence method "Zero-width sweep", A12, Q-F335-7 | Some changed outputs move from Markdown the importer reads to inline `<strong>`, `<em>` or `<del>`, which `Document::from_markdown` drops today. The plan states it with the reviewer's space l counts, a new body-test leg pins today's import of `***a***<strong>a</strong>a`, and the INT accepted the trade under Q-F335-7, since F-X344 imports that HTML |
| Nitpick 1 | Test plan | The mutant row names K14 to K16 RED, K15 on the exact forms |
| Nitpick 2 | Omitted axes | The lost ruby text is F-X345, and the empty code-styled run is folded into F-X337 |
| Nitpick 3 | Pin | 9eeeec64 also changes F-X329 files, none in the Markdown path |

**Pin.** Revision 1 ran on a `git archive b4cfc02f` export with the F-X330 pass 3 diff applied (sha256 c0580662) and was pinned to F-X330's provider checkpoint c636b28d by content (`DESIGN/logs/repin-c636b28d.log`). Revision 2 ran on a `git archive` export of canonical `sprint/s96.1` at 87e1958c (`DESIGN/r2/logs/base-head.txt`), with revision 1's three diffs applied by `patch`. Between c636b28d and 87e1958c no file under `crates/rdocx-html`, `crates/rdocx/tests/regression_test.rs`, `crates/rdocx/src/html.rs`, `crates/rdocx/examples` or `docs/hld/10-bindings-spec.md` changed. Revision 2's diffs apply cleanly to the 87e1958c files and reproduce the prototype (`DESIGN/r2/probes/f335-fix.diff` gives sha256 de265d05). Line citations are at 87e1958c, equal to c636b28d for these files. Canonical has since reached a2b3c903, which changes only other entries of `docs/hld/14-development-backlog.md`. The F-X335 entry still sits at lines 9600-9608. Revision 3 ran on a `git archive` export of canonical 16a61e2b (`DESIGN/r3/logs/base-head.txt`) with revision 2's three diffs applied by `patch`. No file in scope changed between 87e1958c and 16a61e2b, and the F-X335 backlog entry still sits at lines 9600-9608. Canonical has since reached 9eeeec64, which adds two lines to HLD 10 above the Word Markdown paragraph, now at lines 5257-5276, and changes no other file in scope. It also changes `crates/rdocx/src/document.rs`, `field.rs`, `template.rs` and `crates/rdocx/tests/integration_test.rs` for F-X329, none of them on the Markdown path. Revision 4 ran on 24ad2986 (`DESIGN/r4/logs/base-head.txt`), which changes nothing in scope after 9eeeec64. Revision 3's diffs apply cleanly to the 9eeeec64 files. The HLD 10 citations below are at 9eeeec64. The INT re-pins onto the claim Base by content at claim, as Dependency readiness states.

Every run used toolchain 1.97.1, `--locked --offline --jobs 2`, `RUST_MIN_STACK=8388608`, its own export and target, `/private/tmp/s961-f335-*` for revision 1, `/private/tmp/s961-f335-r2-*` for revision 2 and `/private/tmp/s961-f335-r3-*` for revision 3. The `cmarkgfm` wheels were downloaded into scratch, never into the repository. All scratch was removed with `rm -r` afterwards.

## Problem

The backlog entry says the writer emits emphasis "without checking the CommonMark flanking rules". That is not quite what happens. `render_inline_segment` already checks flanking (`crates/rdocx-html/src/markdown.rs:1217-1355`, `delimiters_hold` at `:1394`, added by F-X203), and it falls back to `<strong>`, `<em>` or `<del>` where a `*` or `~` delimiter would not flank. The defect is one level up. `render_inline` (`:1208-1215`) splits the pieces at every empty piece and renders each side alone:

```rust
pieces
    .split(|(text, _)| text.is_empty())
    .map(render_inline_segment)
    .collect()
```

An empty piece is a physical owner boundary. It is pushed around every complex field result and line break (`collect_run_pieces`, `:1002-1186`), and at every `fldSimple`, content control, tracked insertion and custom XML boundary (`collect_paragraph_text`, `:783`). So each side judges the delimiters at the split as if they stood at the edge of the text, which counts as whitespace, the most permissive neighbour. The reader then sees the other side's character or delimiter there instead. Three failing shapes follow:

- **Punctuation inside, a letter outside.** A bold `&` in a field followed by plain `a` is written `**&**a`. The closing `**` sits between punctuation and a letter, so it is not right-flanking and renders literally. The same holds for the opening side, `a**&**a`.
- **Adjacent delimiter runs merge.** Bold text on both sides of a bold field is written `**b****x****b**`. Two segments, such as bold `a` then a bold field `b`, give `**a****b**`, where the rule of three refuses to pair `****` with `**` and the markers render literally. The existing pinned expectation `**A****B****C****D**` (`crates/rdocx-html/src/lib.rs:685`, content controls and an insertion) renders `<strong>ABC****D</strong>` in cmark-gfm. The three-segment `**left****field****right**` (`lib.rs:679`, `:680`, `:683`, `crates/rdocx/tests/regression_test.rs:404118`) reads as bold only because the rule of three happens to pair the runs crosswise.
- **An italic closes and reopens.** An italic run then an italic field is written `*i**x*`. The `**` run both closes and opens, and the rule of three refuses to pair it with the `*` opener, so the text reads `<em>i**x</em>`. Inside one segment, equal marks merge into one span, so this shape could not arise before, and `delimiters_hold` does not model it.
- **A hyperlink writes nothing.** `collect_paragraph_text` (`:777-803`) writes the text before a hyperlink, the link and the text after it as separate segments, each rendered alone. That relies on the link writing `[` and `]` between them. A hyperlink whose text writes nothing, an empty run, an empty run with properties, a comment reference, a symbol or a footnote reference, writes no brackets either. So italic `a`, such a hyperlink, italic `b` is written `*a**b*`, which both validators read as `<em>a**b</em>`, and bold gives `**a****b**`. A `w:hyperlink` with no run at all maps no run and causes no split. Found by the drafter in revision 2 through the F-X337 harness, in all 707 of its random-space failures.

Predecessor RED, on Base plus F-X330. The body test of Test plan fails 2457 of its 9284 cases (`DESIGN/r4/logs/pred-body.log`). The neighbour-class matrix described in Acceptance criteria, 7260 paragraphs, was written by `Document::to_markdown` and read by both validators, pulldown-cmark 0.13.6 and cmark-gfm 0.29.0.gfm.13 (Evidence method below). **2080 of 7260 cases lose emphasis in both validators, the same 2080 in each** (`DESIGN/logs/matrix-pred.log`). Every failure has the run in a complex field (1040 of 1815) or a simple field (1040 of 1815). Plain runs and hyperlinks fail none of their 1815 each. The 6000-paragraph random corpus, seed 2026, fails 1237 (pulldown-cmark 998, cmark-gfm 1188, `DESIGN/logs/fuzz-pred.log`). The document-level zero-width sweep of Evidence method fails 200,846 of 731,710 cases in its space e on the predecessor in pulldown-cmark and 235,363 in cmark-gfm, and revision 2 still fails 100,744 in pulldown-cmark and 121,660 in cmark-gfm there, every one at a hyperlink whose text writes nothing (`DESIGN/r3/logs/space/rev2-ze-fail-items.log`). Expected and actual text for the named shapes:

| Case | Document | Written by the predecessor | Both validators read | Expected |
|---|---|---|---|---|
| Story example | bold `&` in a field, then plain `a` | `**&**a` | `**&**a`, no bold | `&` bold, `a` plain |
| Opening side | plain `a`, bold `&` in a field, plain `a` | `a**&**a` | `a**&**a`, no bold | `&` bold |
| Two segments | bold `a`, bold simple field `b` | `**a****b**` | `<strong>a****b</strong>` | `ab` bold, no `*` |
| Pinned four segments | `lib.rs:685`, `A`, `B`, `C`, `D` bold across controls and an insertion | `**A****B****C****D**` | `<strong>ABC****D</strong>` | `ABCD` bold |
| Italic reopens | italic `i`, italic field `x` | `*i**x*` | `<em>i**x</em>` | `ix` italic |
| Empty hyperlink | italic `a`, a `w:hyperlink` holding an empty run, italic `b` | `*a**b*` | `<em>a**b</em>` | `ab` italic, revision 2 alike |
| Bold italic around a field, control | bold italic `c`, field `x`, `c` | `***c******x******c***` | all bold italic, by the same crosswise pairing as the three-segment bold form | all bold italic. Listed because the fix rewrites it as `***c***___x___***c***` (A7) |

(`DESIGN/logs/pred-pulldown-shapes.log`, `DESIGN/logs/matrix-pred.log`.) The body test is RED on the predecessor as Test plan records.

## Spec reference

- `docs/hld/10-bindings-spec.md`, "Word chart text export", the Word Markdown paragraph at lines 5257-5276, which states the target dialect, CommonMark with GFM tables and strikethrough, and that document text is written so a reader shows it as written.
- `docs/hld/12-testing-strategy.md:5511-5513`, "Presentation semantic export qualification", which names the pinned official cmark-gfm parser with tables and strikethrough as the Markdown validator and lists emphasis negative controls.
- `.claude/plans/F-X203-design.md:544-553`, the F-X203 contract for Issue 332: emphasis whitespace stays outside the markers, and adjacent segments with equal emphasis are not merged across field-format boundaries, breaks or accepted-view structural boundaries. This story keeps that contract.
- CommonMark 0.31.2, "Emphasis and strong emphasis", rules 1 to 17 and the rule of three, and pulldown-cmark 0.13.6 and cmark-gfm 0.29.0.gfm.13 as the pinned readers.

## Approach

### The choice

All product changes are in `render_inline` and `delimiters_hold` in `crates/rdocx-html/src/markdown.rs`, the one writer behind body Markdown, Python and WASM `to_markdown`, and CLI `convert --to md`.

1. **One pass with hard boundaries.** `render_inline` renders all pieces of a link-free run of text in one pass. An empty piece marks a *hard* boundary. Cores never merge across it, and every open span closes at it, so equal marks still do not cross an owner, as F-X203 requires. The delimiters at a hard boundary are judged with the characters and delimiters actually written on the other side.
2. **Close and reopen.** A delimiter run in which a mark closes and the same mark opens again fails in `delimiters_hold`. That run is left to the rule of three, as in `*x**y*`, and was unreachable before rule 1.
3. **Openers carried across runs (contract pass 1, D1).** An HTML tag, such as a strikethrough that fell back to `<del>`, splits the delimiters at one boundary into several runs. A run that both closes and opens has length 3, `_` closing with `__` opening for example, and the rule of three lets it pair with a later run of length 1 or 2 of the same character. So `delimiters_hold` carries the character of every earlier run at the boundary that both closed and opened, and a later run of that character that could close fails, exactly as it would beside an enclosing span of that character. A run that only opens is not carried. The later run of its character then holds the other mark, of length 1 against 2, and the rule of three refuses that pair.
4. **The fallback ladder.** A span is written with `*` delimiters first. Where they fail, it tries `_` delimiters, and where those also fail, an HTML element, as today. At a failing boundary the opening spans move first, which leaves the closing delimiters in place, and the closing spans move only when every opening span is already HTML. Strikethrough has only `~~` and HTML.
5. **A hyperlink that writes nothing (revision 3).** `collect_paragraph_text` gathers the segments first and writes them afterwards. When the runs leave a hyperlink whose pieces all write nothing, that segment is dropped. If the segment before it has the link target of the runs that follow, plain text included, it continues with an empty piece, a hard boundary, in place of the link, so rule 1 judges the delimiters there with the real neighbours, and equal marks still do not cross the link as an owner. Italic `a`, an empty hyperlink, italic `b` is written `*a*_b_`, bold `**a**__b__`, strikethrough `~~a~~<del>b</del>`. Two hyperlinks to one URL with an empty hyperlink between them become one link, as consecutive runs of one URL already do. A hyperlink holding only a space writes its brackets and keeps its segment.

D1's paragraph shows rule 3: bold `a`, a simple field holding italic `&`, a bold, italic and strikethrough `&`, a space, a bold strikethrough `a`. Revision 1 wrote `**a**_&___<del>_&_ a</del>__`, where the `_` after `<del>` pairs with the `__` of the `___` run and both validators lose the bold. Revision 2 writes `**a**_&_<strong><del><em>&</em> a</del></strong>`, which reads as written (`DESIGN/r2/logs/fix-d1-narrow-forms.log`).

### Why `_` before HTML (Q-F335-1, accepted)

Rule 1 alone is enough for rendering. A prototype with rule 1, rule 2 and the existing HTML-only fallback, *option A*, is GREEN on the matrix and the fuzz corpus in both validators (`DESIGN/logs/matrix-fixA.log`, `fuzz-fixA.log`, 0 of 7260, 0 of 6000). It moves the same five pinned expectations to HTML, `**left**<strong>field</strong><strong>right</strong>` and `<strong>left</strong><strong>control</strong><strong>inserted</strong><strong>right</strong>`. The workspace's own importer drops raw Markdown HTML (`crates/rdocx/src/html.rs:636-645`, diagnostic `dropped raw Markdown HTML`). So under option A, bold text that runs across a field, a content control or a tracked insertion, a shape Word documents produce routinely, would lose its bold on `Document::from_markdown`. That is a regression for the three-segment form, which pulldown-cmark, and so the importer, reads as bold today (`DESIGN/logs/pred-pulldown-shapes.log`).

The `_` rung avoids it. Where two `**` runs would merge at a hard boundary, the opening span is written `__`, and a `_` delimiter between a `*` delimiter and the text always flanks. `**left**__control__**inserted**__right__` reads as bold in both validators and imports as bold with no diagnostic (`DESIGN/logs/import-roundtrip.log`):

| Markdown | `from_markdown` bold text | Diagnostics |
|---|---|---|
| `**left****control****inserted****right**`, predecessor | `leftcontrolinserted****right` | none |
| `<strong>left</strong>...<strong>right</strong>`, option A | none | 8 times `dropped raw Markdown HTML` |
| `**left**__control__**inserted**__right__`, this plan | `leftcontrolinsertedright` | none |

`_` cannot replace HTML everywhere. A `_` run cannot open or close inside a word, and `__&__a` fails exactly as `**&**a` does. So the story example stays `<strong>&</strong>a`, and HTML remains the last rung. Across the matrix the HTML fallback drops from 3160 cases under option A to 822 under this plan. An entity form, such as writing the neighbouring letter as `&#97;` so the closer becomes right-flanking, was considered and rejected below.

Boundaries are checked from the left, so a chain of equal spans across fields alternates `**` and `__`. Changing a span's delimiter character changes what every boundary inside it sees as enclosing, so a moved span puts its open boundary, its close boundary and every boundary between them back on the pending list. Each boundary lies inside at most three spans, so the work stays linear.

Residual, accepted: opening spans move first, so a few shapes take HTML where moving the closing span instead would have flanked. Italic `&` then a bold field `x` then `a` is written `*&*<strong>x</strong>a`, where `_&_**x**a` would also read correctly. Both render the same.

### The product change

The prototype is `DESIGN/r3/probes/markdown.fix.rs` (sha256 07ccb427), rustfmt-clean and clippy-clean, as `DESIGN/r3/probes/f335-fix.diff` (sha256 60500983, 241 changed lines) against `markdown.rs` cba56df8. Its change from revision 2's prototype (de265d05) is `DESIGN/r3/probes/f335-rev2-to-rev3.diff` (sha256 f0bf7ad0), and only `collect_paragraph_text` changes. The sweeps and mutants ran on `DESIGN/r3/probes/markdown.evidence.rs` (b5cea139), which differs from the final only in the annotated type of `segments` that clippy refused (`f335-evidence-to-final.diff`, sha256 85da52ea). The body test, `rdocx-html`, fmt and clippy were rerun on the final (`DESIGN/r3/logs/fix-body-final.log`, `fix-rdocx-html-final.log`). Revision 1's change to revision 2 is `DESIGN/r2/probes/f335-rev1-to-rev2.diff` (sha256 099fd8f9). The full form of the first repair, which carries every earlier opener, is kept as `DESIGN/r2/probes/markdown.wide.rs` and `f335-wide.diff` (sha256 4132429a). Option A stays as `DESIGN/probes/markdown.optionA.rs` (a24535f7). In outline:

```rust
/// One emphasis, strikethrough or bold span between two boundaries.
struct Span {
    mark: Mark,
    open: usize,
    close: usize,
    form: Form, // replaces `html: bool`
}

/// The ways a span can be written, in the order they are tried.
#[derive(Clone, Copy, PartialEq, Eq)]
enum Form {
    Star,
    Underscore,
    Html,
}

impl Span {
    fn delimiter(&self) -> &'static str; // "**", "__", "*", "_" or "~~"
    fn escalate(&mut self); // Star to Underscore to Html, strikethrough Star to Html
    fn delimiter_character(&self) -> char; // '*', '_', '~', or '<' for HTML
}

fn render_inline(pieces: &[(String, Marks)]) -> String; // now one pass, `hard: Vec<bool>`
fn collect_paragraph_text(..) -> String; // `segments: Vec<(Option<&str>, Vec<(String, Marks)>)>`, written at the end
fn delimiters_hold(
    before: Option<char>,
    tokens: &[(&Span, bool)],
    after: Option<char>,
    enclosed: &[char], // was `enclosed: bool`
) -> bool; // carries `opened: Vec<char>` across the runs it walks
```

`render_inline_segment` is folded into `render_inline`. In `render_inline`, `hard` has one entry per boundary, an empty piece sets it, a set boundary forbids merging into the previous core, closes the whole span stack, and ends the outermost-mark lookahead. In `delimiters_hold`, a `_` run can open only when it is left-flanking and either not right-flanking or preceded by punctuation, and can close only when it is right-flanking and either not left-flanking or followed by punctuation. An opener that could also close a span of its own character fails when that span encloses the boundary or was opened by an earlier run at the boundary that also closed (`opened`, rule 3), for `_` as well as `*`. A run in which a mark closes and reopens fails. `Form` is a private enum in the existing file. It replaces a boolean with three states that each have their own output, which reduces the cases a reader must consider, and no trait, generic, module or file is added.

### Semver

No public signature changes. Word Markdown output changes next to owner boundaries and where ordinary runs can use the `_` rung instead of a former HTML fallback. The approved microscope clarification also repairs U+000B, U+0085, U+2028 and U+2029 and the four alphabetic-symbol ranges whose classifications differ between the pinned readers. Those Unicode cases can change ordinary-run or hyperlink output even without an owner boundary and even where the predecessor wrote Markdown. A5's byte-identity counts apply to its original matrix, not every Unicode input. The seven samples remain byte-identical.

Some outputs around an owner that writes nothing move from Markdown the importer reads to inline HTML, which `Document::from_markdown` drops today (Q-F335-7, A12). Python `Document.to_markdown`, WASM `to_markdown` and CLI `convert --to md` share these changes. This is a patch-level fidelity fix, with the HTML import trade retained until F-X344.

## Consumer map

| Rule | Entry points and outputs | Shared provider and caller policy | Lifecycle stages compared |
|---|---|---|---|
| Emphasis reads as emphasis beside every neighbour | `rdocx_html::to_markdown`, `to_markdown_with_charts` (`crates/rdocx-html/src/lib.rs:126-133`), `Document::to_markdown` and `to_markdown_with_diagnostics` (`crates/rdocx/src/document.rs`), Python `Document.to_markdown` (`crates/rdocx-py/src/document.rs`), WASM `to_markdown` (`crates/rdocx-wasm/src/lib.rs`), CLI `convert --to md` | `render_inline`, `delimiters_hold`, called once per link-free segment from `push_inline_segment` (`markdown.rs:821`) | Predecessor against fix on one document, read by pulldown-cmark in the test and by cmark-gfm in the probe and the harness |
| Owner boundaries stay unmerged | Same | `hard` boundaries in `render_inline` | Existing `fx203_markdown_*` expectations, moved as A3 states |
| Markdown import keeps the emphasis | `Document::from_markdown` (`crates/rdocx/src/html.rs:886`) | pulldown-cmark with the same options, raw HTML dropped | A6, import probe |
| Table cells | `collect_cell_text` (`markdown.rs:1537`) | Same `collect_paragraph_text` path, cell pipes unaffected | Covered by construction, the cell writer calls the same function |
| Story text, part names, chart titles | `escape_markdown_text` | No emphasis is written | Unaffected |
| Excluded | rpptx Markdown | Its own writer (`docs/hld/10-bindings-spec.md:5309-5319`) | Inventory only |

## Behavior contracts and evidence

The target dialect is the one F-X330 states, CommonMark with GFM tables and strikethrough, read by pinned pulldown-cmark 0.13.6 under `ENABLE_TABLES | ENABLE_STRIKETHROUGH` (`crates/rdocx/src/html.rs:588`) and by cmark-gfm 0.29.0.gfm.13 with the `table` and `strikethrough` extensions and raw HTML kept.

| Surface or placement | Exact behavior and boundary examples | Primary source identity and location | Local discriminator or pending evidence |
|---|---|---|---|
| Hard boundary | Spans close at it, cores do not merge across it, its delimiters are judged with the real neighbours. Bold `b`, bold field `x`, bold `b` gives `**b**__x__**b**` | F-X203 contract, CommonMark flanking rules | A1, A3, A10 |
| Close and reopen | A run where a mark closes and opens again fails. Italic `i`, italic field `x` gives `*i*_x_` | CommonMark rule of three | A2, A10 |
| Text around a hyperlink that writes nothing | The hyperlink is an empty piece in the surrounding text. Italic `a`, an empty hyperlink, italic `b` gives `*a*_b_`. A hyperlink holding only a space gives `*a*[ ](https://example.com/)*b*` | F-X203 owner contract, CommonMark flanking rules | A7, A11, C12 to C14 |
| Carried opener | A later run fails when it could close and an earlier run at the boundary that both closed and opened has its character. D1's paragraph gives `**a**_&_<strong><del><em>&</em> a</del></strong>`. An earlier run that only opens is not carried: bold, strikethrough and italic `a` then bold strikethrough `a` stays `**~~*a*a~~**` | CommonMark rule of three, 3 + 1 and 3 + 2 pair, 1 + 2 does not | A7, A10, C10, C11 |
| `_` rung | Tried after `*`, before HTML, never for strikethrough. Opening spans move first. A moved span rechecks every boundary it covers | CommonMark emphasis rules 2, 4, 6 and 8, for `_` and `__` | A1, A4, A10 |
| HTML rung | Unchanged from F-X203: `<strong>`, `<em>`, `<del>`. Bold `&` in a field before `a` gives `<strong>&</strong>a` | Existing writer | A1 |
| Ordinary runs | In the original A5 matrix, byte-identical unless the predecessor wrote HTML there. The Unicode cases of the approved microscope clarification additionally change where needed for both readers. Bold `x` then italic `&` was `<strong>x</strong><em>&</em>` and is `**x**_&_` | Matrix comparison | A5 |

## Dependency readiness

The backlog declares `**Depends on**: F-X330` (`docs/hld/14-development-backlog.md:9604`). F-X330 is `done` (`docs/sprints/BACKLOG.md:912`, `docs/sprints/CURRENT_SPRINT.md:70`), integrated as 3f921ab4 with provider checkpoint c636b28d, so the edge is satisfied for implementation. Its approved plan and both INT clarifications (`.claude/plans/F-X330-design.md:315-325`) govern the escaping this story leaves untouched: block markers, delimiter rows, indentation references, `&` references, code spans and `one_line`. This story changes no escaping function. `render_inline` receives cores already escaped by `push_escaped`, and `escape_block_starts` still runs on its output. `delimiters_hold` reads an escaped character such as `\*` by its last character, as the reader does. The F-X330 body test stays GREEN on the prototype (`DESIGN/r2/logs/fix-body.log`). Re-pin at the claim Base by content. `markdown.rs` still has `render_inline` splitting on `text.is_empty()` and `Span` with `html: bool`. The four `lib.rs` expectations in A3 still read `**left****field****right**` (twice), `**left****control****inserted****right**` and `**A****B****C****D**`. `regression_test.rs` still has `"**left****field****right**\n\n"` in `fx203_markdown_simple_field_keeps_accepted_revisions_and_owner_boundaries` and the anchor `assert_eq!(header_cell, "|-|-|");` closing `markdown_line_endings_and_delimiter_rows_keep_document_text`. At the original design pin no other S96.1 story was registered against `markdown.rs`. F-X337 and F-X345 now follow this provider in that file, and F-X344 changes the importer after it. They must re-pin to the actual integrated provider.

## Evidence method

### Document probe

The F-X330 microscope pass 3 method, reused. An untracked probe example in the design export, `DESIGN/r2/probes/f335probe.rs`, builds each case through `OpcPackage`, writes it with `Document::to_markdown`, and reads each non-whitespace character with its marks through pulldown-cmark 0.13.6, counting `Strong`, `Emphasis` and `Strikethrough` tags and the inline HTML `<strong>`, `<em>`, `<del>` tags. It prints one JSON line per case. `DESIGN/r2/probes/check.py` renders the same Markdown with cmark-gfm through the `cmarkgfm` 2025.10.22 Python binding (`markdown_to_html_with_extensions`, `CMARK_OPT_UNSAFE`, extensions `table` and `strikethrough`), reads the marks from the HTML, and compares both readings with the document. The binding reports `cmark_version_string` 0.29.0.gfm.13 (`DESIGN/logs/cmark-version.log`). That is the library version of the cmark-gfm executable HLD 12 and F-X276 pin, but the pin itself is that executable, sha256 f05a86b6, which has no physical custody on this machine (`.claude/reviews/F-X284-opening-review.md:137`). So this leg is the same library version through a different artefact, the wheel `cmarkgfm-2025.10.22-cp314-cp314-macosx_11_0_arm64.whl`, sha256 974eb8a6, the wheel the F-X330 microscope pass 3 used (Q-F335-2).

The probe's `matrix` and `fuzz` modes write each case as its own document. The `matrixb` and `fuzzb` modes write all cases as paragraphs of one document and split at the blank line, about 50 times faster. The predecessor batch output equals the per-document output byte for byte on all 7260 matrix and 6000 fuzz cases (`DESIGN/logs/batch-identity.log`). The `xml` mode writes given run XML as one paragraph.

### Exhaustive harness (contract pass 1, S1)

`DESIGN/r2/probes/space.rs.txt` is an untracked `#[cfg(test)]` module appended to `markdown.rs` in the design export only. It calls `render_inline` directly on generated pieces, with no document, and writes one line per case: the Markdown, the visible characters and a mark digit per character. A core is a written piece and its visible text. Between two cores sits one of four separators: none, a hard boundary (an empty piece), a whitespace gap, or a gap then a hard boundary. Every core takes one of the 8 combinations of bold, italic and strikethrough.

| Space | Cases | Cores | Alphabet | Separators and edges |
|---|---|---|---|---|
| a, exhaustive | 1,778,736 | 1 to 3 | `a`, `&`, `\*`, `\_`, the code span `` `c` ``, `a&` | all four, no edge boundary |
| b, exhaustive | 4,260,880 | 1 to 4 | `a`, `&` | all four, no edge boundary |
| r, random, seed 2026 | 2,000,000 | 1 to 8 | space a's | uniform, a hard boundary at each edge at even odds |
| s, random, seed 335 | 1,000,000 | 2 to 6 | space a's | strikethrough on each core at 75 percent, bold and italic at even odds, a hard boundary between cores at 50 percent and at each edge at 30 percent |

Space s is the INT's random leg weighted towards strikethrough with bold and italic at one boundary. Two judges read every dump: `DESIGN/r2/probes/f335judge.rs`, an untracked rdocx example reading with pulldown-cmark 0.13.6, and `DESIGN/r2/probes/judge.py` over the same `cmarkgfm` binding. A case whose output has two code spans touching (` `` `) reads as one span in every build and is skipped (Q-F335-6, owned by F-X337): 3454 in space a, 6776 in r and 3415 in s, the same in every build. Runner scripts are `dump.sh`, `judge-all.sh`, `diffjudge.py`, `run-rev.sh`, `run-narrow.sh` and `run-mutants.sh` in `DESIGN/r2/probes/`.

Results, failing cases in each validator (`DESIGN/r2/logs/space-rev1-wide.log`, `space-rev2.log`, per space and judge under `DESIGN/r2/logs/space/`):

| Build | Space a | Space b | Space r | Space s |
|---|---|---|---|---|
| Revision 1 prototype, 8f56d6f3 | 0 | 276 | 366 | 709 |
| Revision 2 prototype, de265d05 | **0** | **0** | **0** | **0** |
| Full first repair, every opener carried | 0 | 0 | 0 | 0 |

Each count is the same in pulldown-cmark and cmark-gfm. Revision 1's counts in spaces a and b equal the reviewer's. Every revision 1 failure in spaces b, r and s, 276, 366 and 709, has D1's shape, a `<del>` tag followed by a `_` run that pairs with an earlier `___` (`DESIGN/r2/logs/space/rev1-fail-shapes.log`). Outputs changed against revision 1:

| Build | Space a | Space b | Space r | Space s |
|---|---|---|---|---|
| Revision 2 prototype | 0 | 360 | 477 | 916 |
| Full first repair | 34,216 | 97,988 | 53,277 | 40,500 |

The full form's extra changes take HTML where revision 1 already read correctly. In space a, 22,634 of its 34,216 changes add HTML and drop a `_`, as `**~~*a*a~~**` becoming `__<del><em>a</em>a</del>__` (`DESIGN/r2/logs/space/wide-vs-rev1-kinds.log`). The narrowed rule leaves those alone, because an earlier run that only opens cannot pair with the later one.

### Zero-width sweep (revision 3, contract pass 2, nitpick 2)

The `render_inline` harness cannot reach a shape that `collect_paragraph_text` assembles from separately rendered segments, so revision 3 adds a document-level harness, `DESIGN/r3/probes/zspace.rs.txt`, an untracked `#[cfg(test)]` module appended to `rdocx-html`'s `lib.rs` in the design export only. It builds paragraph XML, writes it with `to_markdown(&HtmlInput)`, the writer `Document::to_markdown` calls, and splits the output at a sentinel paragraph between cases. Cores are text runs. Between two cores sits one of 27 items: adjacent runs, a space run, the next core in a simple field or in a hyperlink, and every zero-width item found that can sit between segments:

- hyperlinks that write nothing: holding an empty run, no run, an empty bold run, a comment reference, a symbol, an empty simple field, a footnote reference, two such hyperlinks in a row, one before a hyperlinked core and one before an empty simple field
- a hyperlink holding only a space, which writes its brackets, the control
- an empty simple field, an empty complex field, a bookmark, a comment range with its reference, a proofing mark, an empty bold run, an empty content control, an empty insertion, deleted text, an empty smart tag, empty custom XML and a footnote reference

| Space | Cases | Cores | Between and around |
|---|---|---|---|
| e, exhaustive | 731,710 | 1 to 3 of `a` or `&`, with no mark, bold, italic, both, or strikethrough | each of the 27 items between two cores |
| g, exhaustive | 219,510 | 1 or 2, the same | the same, and none or one of 8 zero-width items at each edge |
| l, exhaustive | 170,310 | 1 to 3, the same | a hyperlink holding each of 12 zero-width items, and one holding an empty insertion and an empty field |
| r, random, seed 3353 | 400,000 | 1 to 6 of `a`, `&`, `*`, `_`, `a.`, `.a`, any of the 8 mark sets | 0 to 3 items between cores, 0 to 2 zero-width items at each edge |

Code runs are left out, since touching code spans are F-X337's (Q-F335-6). The judges are `DESIGN/r3/probes/f335zjudge.rs` (pulldown-cmark 0.13.6) and `DESIGN/r3/probes/zjudge.py` (cmark-gfm through the same binding). Failing cases, pulldown-cmark and cmark-gfm (`DESIGN/r3/logs/space-run.log`, `space-l-and-mutants.log`, per space and judge under `DESIGN/r3/logs/space/`):

| Build | Space e | Space g | Space l | Space r |
|---|---|---|---|---|
| Predecessor, cba56df8 | 200,846 and 235,363 | 37,422 and 45,360 | 41,490 and 48,564 | 100,779 and 124,234 |
| Revision 2, de265d05 | 100,744 and 121,660 | 18,711 and 22,680 | 44,094 and 52,176 | 65,729 and 82,695 |
| Revision 3, b5cea139, the final's code | **0 and 0** | **0 and 0** | **0 and 0** | **0 and 0** |

Every revision 2 failure in space e is at a hyperlink whose text writes nothing (`DESIGN/r3/logs/space/rev2-ze-fail-items.log`). Revision 3 changes 165,744, 31,752, 68,382 and 137,211 outputs against revision 2 in spaces e, g, l and r. Of them, 44,084 in space e read correctly in revision 2 as well (`DESIGN/r3/logs/space/rev3-vs-rev2-correct-changes.log`). They are delimiter runs that read correctly only by the rule of three's crosswise pairing, such as `***a*****a**` becoming `***a***__a__`, and 2000 cases where two hyperlinks to one URL around an empty hyperlink become one link. The `render_inline` spaces a, b, r and s were rerun on revision 3 and fail 0 in both validators, as for revision 2, since `render_inline` does not change.

The import trade (contract pass 3, S1). Measured by the reviewer in space l against K14, revision 2's behaviour for this path, revision 3 writes `<strong>`, `<em>` or `<del>` where revision 2 wrote none in 30,948 cases, and revision 2's form read correctly under pulldown-cmark, the importer's parser, in 13,404 of them. So those paragraphs, which imported with their marks, now render correctly but lose a mark on `Document::from_markdown`, as bold italic `a`, an empty hyperlink, bold `a`, plain `a`, written `***a***<strong>a</strong>a`, imports with bold on the first `a` only and two `dropped raw Markdown HTML` diagnostics, where revision 2's `***a*****a**a` imported with both. The same holds since revision 1 for empty fields, content controls and insertions. Joining the text with no boundary, K15, moves the HTML rather than removing it, avoiding it in 4,304 cases and adding it in 4,392, so neither rule dominates. The INT accepted the trade under Q-F335-7, because F-X344 makes the importer read the inline HTML emphasis this writer writes.

Items that are not owners, a bookmark, a comment range, a proofing mark, an empty run, deleted text and a footnote reference, leave the runs on either side in one piece, written `**aa**`. Owners that write nothing, an empty field, content control, insertion, smart tag, custom XML element or hyperlink, give `**a**__a__`. An empty simple field inside a hyperlink also leaves `**aa**`, because the hyperlink then holds no run. Both read as written.

## Acceptance criteria

Matrix fixture, built in code in the new rdocx test: one paragraph per case. The run under test is bold, italic, or bold and italic. Its text is `x`, `&`, `*`, `x&` or `&x`. Its holder is a plain run, a complex field result (`AUTHOR`), a `fldSimple` or a hyperlink. Its left neighbour is one of 11 classes: the start of the text, whitespace (`a `), punctuation (`a.`), escaped punctuation (`a*` and `a_`, written `\*` and `\_`), a letter (`a`), a bold, italic, or bold and italic letter run (`b`, `i`, `c`), and a bold or italic punctuation run (`&`). Its right neighbour is the mirror set. That is 4 holders, 3 marks, 5 texts and 11 by 11 neighbours, 7260 cases. A random leg adds 2000 seeded paragraphs mixing the four holders, strikethrough and 27 tokens. Three named paragraphs follow: bold strikethrough in a simple field before a strikethrough run, D1's paragraph, and bold, strikethrough and italic `a` before bold strikethrough `a`. Then `a` and `b` under each of bold, italic, both and strikethrough, around an empty hyperlink, a hyperlink holding only an empty field or a comment reference, two empty hyperlinks, and a hyperlink holding only a space. The last paragraph is A12's. The Markdown comes from `Document::from_bytes(..).to_markdown()`.

| ID | Input or setup | Expected observation or refusal | Consumers | Local test | Final gate or pending evidence |
|---|---|---|---|---|---|
| A1 | Matrix, every neighbour class, every holder | Every non-whitespace character reads with exactly its document marks under pulldown-cmark 0.13.6, no `*`, `_` or `~` delimiter left as text | Body, Python, WASM, CLI | `markdown_emphasis_reads_as_emphasis_beside_every_neighbour` in `crates/rdocx/tests/regression_test.rs` | cmark-gfm leg, probe `matrixb` with `check.py`, 0 of 7260 |
| A2 | Italic, then an italic field | `*i*_x_`, read as italic | Body | Same, exact form | Same |
| A3 | The five pinned owner-boundary expectations | `**left**__field__**right**` (`lib.rs:679`, `:680`, `regression_test.rs:404118`), `**left**__control__**inserted**__right__` (`lib.rs:683`), `**A**__B__**C**__D__` (`lib.rs:685`). Each still shows one span per owner. Two change what a reader sees, `lib.rs:683` and `:685`, which read `leftcontrolinserted****right` and `ABC****D` today. The three-segment forms at `lib.rs:679`, `:680` and `regression_test.rs:404118` already read as bold and move only for consistency, because the uniform rule writes `__` there. The only existing expectations that move | `rdocx-html` body writer, `fx203` tests | Moved expectations, `DESIGN/r3/probes/f335-rdocx-html-lib.diff` (sha256 81947547) and the one line in `f335-body-test.diff` | none |
| A4 | Random leg, 2000 paragraphs, with strikethrough | As A1 | Body | Same | cmark-gfm, probe `fuzzb` at seeds 2026, 7 and 911, 0 of 18000 |
| A5 | Plain runs and hyperlinks in the matrix | Hyperlinks byte-identical to the predecessor (1815 of 1815). Plain runs byte-identical (1527 of 1815) except the 288 where the predecessor wrote HTML, now `_` in 256 and partly HTML in 32. Revision 2's matrix output is byte-identical to revision 1's on all 7260 | Body | Design evidence, `DESIGN/logs/pred-vs-fix-md-delta.log`, `DESIGN/r2/logs/fix-vs-rev1-matrix.log` | none |
| A6 | `Document::from_markdown` of A3's forms | Bold kept, no diagnostic | Importer | Design evidence, `DESIGN/logs/import-roundtrip.log` | none |
| A7 | Named forms | `<strong>&</strong>a`, `a<strong>&</strong>a`, `**b**__x__**b**`, `***c***___x___***c***`, `*i*_x_`, `**~~x~~**<del>s</del>` for bold strikethrough in a field before strikethrough, `**a**_&_<strong><del><em>&</em> a</del></strong>` for D1's paragraph, `**~~*a*a~~**` for three marks opening together, and for text around an empty hyperlink `**a**__b__`, `*a*_b_` and `~~a~~<del>b</del>`, with `*a*[ ](https://example.com/)*b*` for a hyperlink holding only a space, and `***a***<strong>a</strong>a` for the import trade, are each one written paragraph | Body | Same test, exact forms | none |
| A8 | Seven harness samples | Markdown and every hashed artefact unchanged | `generate_all_samples`, harness | Design evidence | Hash harness at final gate |
| A9 | Existing Markdown and exporter controls | Unchanged, except A3 | Body, tables, charts, round trips, CLI | Test plan list | Final gate |
| A10 | Exhaustive harness, spaces a, b, r and s | 0 failing in both validators in every space | `render_inline` | Design evidence, `DESIGN/r2/logs/space-rev2.log` | Rerun at the final gate from custody |
| A11 | Zero-width sweep, spaces e, g, l and r, at document level | 0 failing in both validators in every space | `collect_paragraph_text`, `render_inline`, `to_markdown` | Design evidence, `DESIGN/r3/logs/space-run.log`, `space-l-and-mutants.log`. The body test's empty-hyperlink legs | Rerun at the final gate from custody |
| A12 | Bold italic `a`, an empty hyperlink, bold `a`, plain `a` | Written `***a***<strong>a</strong>a`, read as written. `Document::from_markdown` of it keeps bold on the first `a` only and records two `dropped raw Markdown HTML` diagnostics, today's behaviour, pinned until F-X344 changes it | Body, importer | Same test, exact form and import assertions | none |

Backlog promises: every bold, italic and bold-italic run renders as emphasis for every named neighbour class, start or end of text, whitespace, punctuation, escaped punctuation, alphanumeric and another emphasis run (A1, A4, A7, A10), under both pinned validators (A1, A4, A10 cmark-gfm legs). Where `*` cannot flank, it falls back to `_` where valid and to `<strong>`, `<em>` or `<del>` otherwise, with the choice justified and accepted (Approach, Q-F335-1). Predecessor RED and fixed GREEN (Test plan). Independent review and its own labelled commit (checklist). The harness result is declared (Hash harness).

## Test matrix

| Case | Modes or state combined | Expected difference or agreement | Wrong implementation rejected |
|---|---|---|---|
| C1 | Field and simple field holders against every neighbour | Emphasis reads in both validators | The predecessor itself, which judges a hard boundary as the edge of the text, 2080 of 7260 RED |
| C2 | Equal marks on both sides of a field | `**`/`__` alternation, one span per owner | K1 ignores empty pieces, K2 keeps spans open across a hard boundary, K3 merges cores across it, K5 drops the `_` rung |
| C3 | Italic, then an italic field | `*i*_x_` | K4, no close and reopen rule |
| C4 | `_` inside a word | HTML, not `_` | K6, `_` given the `*` flanking rules |
| C5 | An inner `_` opener inside an outer `__` span | No both-flanking `_` opener that could close the outer span | K7, enclosure checked for `*` only |
| C6 | A span that moves to `_` with boundaries inside it | Inner boundaries rechecked | K8, only the span's own two boundaries rechecked |
| C7 | A chain of equal spans across fields | Checked from the left, alternation | K9, checked from the right |
| C8 | A boundary where opening and closing spans both could move | Opening first | K10, all spans at the boundary move together |
| C9 | Bold and strikethrough start together in a field, strikethrough runs on past it | Strikethrough stays innermost, `**~~x~~**<del>s</del>` | K11, lookahead runs past the hard boundary |
| C10 | D1's paragraph, a `_` run after `<del>` at a boundary where `___` closed and opened | `**a**_&_<strong><del><em>&</em> a</del></strong>` | K12, no carried openers, which is revision 1 |
| C11 | Three marks opening together, `**`, `~~`, `*` | `**~~*a*a~~**`, unchanged from revision 1 | K13, every earlier opener carried, the full first repair |
| C12 | Text with marks on both sides of a hyperlink that writes nothing | `*a*_b_`, read as written | K14, the split restored, which is revision 2 |
| C13 | Equal marks on both sides of an empty hyperlink | One span per side | K15, the segments joined without the empty piece |
| C14 | A hyperlink whose only content leaves an empty piece, such as an empty insertion or field | Treated as writing nothing | K16, a link judged empty only when it holds no piece at all |

Re-screened on the revision 2 prototype (`DESIGN/r2/logs/mutants-run.log`, per mutant `DESIGN/r2/logs/mutants/Kn.log` and `Kn-html.log`, diffs `DESIGN/r2/probes/mutants/markdown.Kn.diff`). Each mutant was rendered over the four harness spaces, and only its outputs that differ from revision 2 were judged by both validators, since every revision 2 output reads correctly. Its exact forms were checked through the document probe (the matrix and the three named paragraphs), and `cargo test -p rdocx-html` was run. `markdown.rs` was restored to the prototype and verified after the run (sha256 de265d05). The implementer reruns them against the body test itself. Failing counts are pulldown-cmark then cmark-gfm.

| Mutant | Change | Outputs differing from revision 2, spaces a, b, r, s | Failing among them | Exact forms missing | `rdocx-html` | Verdict |
|---|---|---|---|---|---|---|
| K1 | an empty piece no longer marks a hard boundary | 819,204, 2,518,916, 1,124,294, 742,521 | 0 | `**b**__x__**b**`, `***c***___x___***c***`, `*i*_x_`, D1, `**~~x~~**<del>s</del>` | RED, the A3 owner expectations | RED |
| K2 | a hard boundary does not close the open spans | 679,392, 2,175,712, 999,106, 635,159 | 0 | the first three, D1 | RED | RED |
| K3 | cores merge across a hard boundary | 95,508, 337,428, 180,751, 205,372 | 0 | the first three | RED | RED |
| K4 | no close and reopen rule | 7,806, 22,073, 14,872, 3,638 | 7,797, 21,897, 14,591, 3,582 in both | `*i*_x_` | GREEN | RED |
| K5 | no `_` rung, straight to HTML | 675,085, 1,913,290, 969,261, 660,425 | 0 | the first three, D1 | RED | RED |
| K6 | `_` judged by the `*` rules | 14,017, 127,263, 27,268, 13,445 | 4,173 and 6,017, 63,097 and 91,723, 8,415 and 11,937, 5,095 and 6,632 | none | GREEN | RED |
| K7 | the enclosing check, carried openers included, only for `*` | 0, 852, 1,197, 1,207 | 0, 276, 398, 713 in both | D1 | GREEN | RED |
| K8 | a moved span rechecks only its own two boundaries | 0, 356, 477, 312 | 0 | none | GREEN | survives, equivalent in rendering in all four spaces |
| K9 | boundaries checked from the right | 175,918, 666,802, 419,303, 421,219 | 0 | `**b**__x__**b**`, `***c***___x___***c***` | RED | RED |
| K10 | opening and closing spans move together | 735,760, 2,205,866, 1,060,637, 750,330 | 0 | the same five as K1 | RED | RED |
| K11 | the outermost-mark lookahead runs past a hard boundary | 176,208, 601,040, 311,499, 354,673 | 0 | `**~~x~~**<del>s</del>` | GREEN | RED |
| K12 | no carried openers, which is revision 1 | 0, 360, 477, 916 | 0, 276, 366, 709 in both | D1 | GREEN | RED |
| K13 | every earlier opener carried, the full first repair | 34,216, 97,646, 52,832, 39,639 | 0 | `**~~*a*a~~**` | GREEN | RED on the narrowing leg, valid in rendering, not adopted (Q-F335-5) |
| K14 | a hyperlink that writes nothing keeps its own segment, which is revision 2 | e 165,744, l 68,382 | e 100,744 and 121,660, l 44,094 and 52,176 | the empty-hyperlink forms `**a**__b__`, `*a*_b_`, `~~a~~<del>b</del>` | GREEN | RED |
| K15 | the segments around it joined without the empty piece | e 92,608, l 30,656 | 0 | `**a**__b__` and the other empty-hyperlink forms, written as one span (`DESIGN/r3/logs/mutants/K15-body.log`) | GREEN | RED on the exact forms, valid in rendering |
| K16 | a hyperlink judged to write nothing only when it holds no piece at all | e 0, l 35,082 | l 21,597 and 26,061 | none | GREEN | RED, through space l alone |

K1 to K13 were screened on revision 2. Revision 3 changes only `collect_paragraph_text` (`DESIGN/r3/probes/f335-rev2-to-rev3.diff`), and none of their sites, so their verdicts stand, and the `render_inline` spaces they were judged on give the same outputs on revision 3. K14 to K16 cover rule 5. They were screened over the zero-width spaces e and l, judging only the outputs that differ from revision 3, with `cargo test -p rdocx-html` (`DESIGN/r3/logs/mutants-run.log`, per mutant `DESIGN/r3/logs/mutants/`, diffs `DESIGN/r3/probes/mutants/`). K14 is revision 2's behaviour for this path, so revision 2 run against the revision 3 body test is also its body-test run (`DESIGN/r3/logs/rev2-body.log`).

K7 and K8 stay, as Q-F335-4 rules. K7 is now killed. With the carried openers in the enclosing check, restricting that check to `*` brings D1 back, 276 failures in space b, and drops D1's exact form. K8 survives. It changes 356, 477 and 312 outputs in spaces b, r and s, and every one reads correctly in both validators, so in these spaces the inner-boundary recheck never changes the rendered result. It only takes HTML a little more often. Revision 2 writes `**&**<del>a<em>&</em><strong>a</strong></del>`, where K8 writes `**&**<del>a<em>&</em>**a**</del>` (`DESIGN/r2/logs/mutants/K8-examples.log`). Escalation only moves forward, so the recheck can only make the output more cautious, never wrong.

Omitted axes: headings, list items, quotes and table cells reach `render_inline` through the same `collect_paragraph_text`, and block escaping runs after it unchanged, so the paragraph context stands for them. Findings outside this story, each with an owner: a `w:ruby` run writes neither its base text nor its annotation, so `a`, ruby with base `q`, `b` loses the `q`, which is F-X345, and an empty code-styled run writes a literal two-backtick span, which is folded into F-X337 with adjacent code runs. Code spans are pieces whose core starts and ends with a backtick, read as punctuation as before, which space a confirms beside every neighbour class. Two code spans that touch, such as `HTMLCode` runs in two owners, are written `` `c``c` `` and read as one span in every build, outside this story and owned by F-X337, which depends on F-X335 (Q-F335-6). Line and page breaks were already whitespace on both sides of the split. Bindings call `Document::to_markdown` with no further processing, so the body test covers Python and WASM, and the full Python suite runs at the final gate.

## Rejected alternatives

- **Option A, rule 1 and rule 2 with HTML only.** Smaller, 55 changed lines in `markdown.rs` against this plan's 241, and GREEN in both validators. It moves A3's expectations to HTML, which the workspace's importer drops, so bold across fields, controls and insertions stops round-tripping (Approach). Q-F335-1 chose `_`.
- **Close and reopen applied across the whole token list at a boundary,** the reviewer's second repair. Also 0 failures, but it changes 348,744 outputs in space a and forbids the intended `**b**__x__**b**` alternation. Rejected by the INT's ruling.
- **The first repair carrying every earlier opener.** 0 failures, but 34,216 to 97,988 more changed outputs per space, mostly HTML where revision 1 read correctly, because a run that only opens cannot pair with the later one. Not adopted under Q-F335-5, and kept in custody as measured (`DESIGN/r2/probes/markdown.wide.rs`, `f335-wide.diff`).
- **Pass the neighbouring characters into the per-segment renderer.** A segment's first written character depends on its own fallback choice, so the segments would depend on each other, and adjacent delimiter runs still merge. One pass with hard boundaries models both.
- **Write a neighbouring letter as a character reference,** `**&**&#97;`, so the closer becomes right-flanking. Pure CommonMark, but it changes the spelling of text that is not emphasised, and it cannot separate merged runs.
- **Merge equal marks across owner boundaries,** `**leftfieldright**`. Simplest output, but it breaks the F-X203 owner contract and its tests.
- **Model the rule of three exactly.** Needs the original length of each opener's run at another boundary. Rules 2 and 3 cover the newly reachable shapes, and the existing `length > 3` rule covers the rest, as the exhaustive spaces show.

## Test plan

| Timing | Category | Test | Asserts |
|---|---|---|---|
| local scoped | regression | New `markdown_emphasis_reads_as_emphasis_beside_every_neighbour` in `crates/rdocx/tests/regression_test.rs`, a top-level `#[test]` directly after `markdown_line_endings_and_delimiter_rows_keep_document_text`, anchored by function name. rustfmt-clean and clippy-clean text `DESIGN/r4/probes/body-test-block.rs` (sha256 abe3cec8), with the A3 regression line as `DESIGN/r4/probes/f335-body-test.diff` (sha256 793885c1) | A1, A2, A4, A7, A12 |
| local scoped | regression | Move the five A3 expectations | A3 |
| local scoped | regression | Predecessor: the claim Base with only the new test, own `CARGO_TARGET_DIR`, `cargo test --locked --offline -p rdocx --test regression_test -- markdown_emphasis_reads fx203_markdown markdown_line_endings` | RED in the new test only: 5 passed and 1 failed, **2457 of 9284 cases lose emphasis**, the first twelve all field-held, such as `**x****b**` and `**x***&*` (`DESIGN/r4/logs/pred-body.log`). The `fx203_markdown` controls pass with their old expectations. Revision 2's source against revision 3's test fails 9 of 9283, the bold, italic and strikethrough legs around an empty hyperlink, one with a comment reference and two empty hyperlinks, as `*a**b*` (`DESIGN/r3/logs/rev2-body.log`) |
| local scoped | regression | Fixed source, the same command, and `cargo test --no-fail-fast -p rdocx-html` | GREEN, 6 passed with A12's import pin (`DESIGN/r4/logs/fix-body.log`), then 15, 9 and 1 passed (`DESIGN/r3/logs/fix-rdocx-html.log`) |
| local scoped | regression | Mutants K1 to K16 with sha256 and verified restore, each against the new test, the exhaustive harness or zero-width sweep, and `rdocx-html` | K1 to K7 and K9 to K13 RED, K8 equivalent in rendering and kept, K14 to K16 RED, K15 on the exact forms, as the Test matrix records |
| local scoped | regression | Controls on the fixed source: `cargo test -p rdocx --lib -- markdown fx217 roundtrip fx281_chart`, `cargo test -p rdocx --test regression_test -- accepted_ every_exporter_writes_what_the_text_readers_read fx203_markdown unrendered_number_formats_survive_without_decimal_coercion markdown_line_endings markdown_emphasis`, the whole CLI integration binary | 26, 43 and 129 passed (`DESIGN/r3/logs/fix-lib-controls.log`, `fix-regression-controls.log`, `fix-cli.log`) |
| local scoped | risk rider | `cargo fmt --all --check`, `cargo clippy -p rdocx-html -p rdocx -p rdocx-cli --all-targets --all-features -- -D warnings`, `python3 scripts/prose_check.py` | Pass. The first clippy run caught `type_complexity` on the annotated `segments` (`DESIGN/r3/logs/fix-clippy-try1-type-complexity.log`), fixed by letting the type be inferred. Then fmt and strict clippy were clean (`DESIGN/r3/logs/fix-fmt.log`, `fix-clippy.log`), and again with revision 4's test (`DESIGN/r4/logs/fix-fmt.log`, `fix-clippy.log`) |
| local scoped | oracle | The cmark-gfm leg: `f335probe matrixb` and `fuzzb 6000` at seeds 2026, 7 and 911 through `check.py`, and the exhaustive harness through both judges, on the fixed source | 0 failing in both validators (`DESIGN/r2/logs/matrix-fix.log`, `fuzz-fix-*.log`, `space-rev2.log`, and for revision 3 `DESIGN/r3/logs/space/rev3-*.log`). Revision 3 changes no code these legs reach but through `collect_paragraph_text`, which the matrix and fuzz corpora hold no empty hyperlink for |
| local scoped | oracle | The zero-width sweep, spaces e, g, l and r, through both judges, on the predecessor, revision 2 and the fixed source | 0 failing on the fixed source in both validators, the predecessor and revision 2 RED as Evidence method records |
| final sprint | oracle | The cmark-gfm leg, the exhaustive harness and the zero-width sweep rerun from custody, then the pinned executable leg once it is back in custody (Q-F335-2) | 0 failing |
| final sprint | risk rider | `/verify --full` with the hash harness and the Python suite | Pass, harness unchanged |

Test gate: regression.

The new test renders 9284 paragraphs in one document. In revision 1 on a quiet machine it ran in 9.6 s alone in a debug build. In revision 4, under a load average near 150, it ran with its five controls in 53.3 s (`DESIGN/r4/logs/fix-body.log`). If that is too slow for the binary, the random leg can drop to 1000 paragraphs, since every mutant it catches is also caught by the matrix, the exact forms or the harnesses.

## HLD impact

- `docs/hld/10-bindings-spec.md`, "Word chart text export", in the Word Markdown paragraph, after "Outside code spans, headings, body table cells, chart table cells and chart titles write every line ending as `<br>`, and headings and body table cells write a page break as a space." (lines 5271-5273), add: "Bold, italic and strikethrough are written with `**`, `*` and `~~` where CommonMark reads them as emphasis next to the characters and delimiters actually written beside them, also across a field, content control or tracked change boundary, or a hyperlink whose text writes nothing, where each side keeps its own span. Where `*` cannot open or close, bold and italic are written with `__` or `_`, and where neither can, as `<strong>`, `<em>` or `<del>`."
- `docs/hld/14-development-backlog.md`, `### F-X335`, line 9608: at approval the INT replaces "without checking the CommonMark flanking rules, so" with "judging the delimiters at a field, content control or tracked change boundary as if they stood at the edge of the text, so", and adds after "...which the plan must then declare.": "Widened on 2026-11-14 by the design: under Q-F335-1, a span whose `*` delimiters cannot flank is written with `_` before falling back to HTML, so emphasis across owner boundaries still imports as emphasis." The title stays (Q-F335-3).

## Risk routing

- **Shared semantic behavior with multiple consumers**: body, Python, WASM and CLI share the one writer, compared on the same documents (Consumer map).
- **External oracle comparison**: pulldown-cmark 0.13.6 is pinned in `crates/rdocx/Cargo.toml:43`. cmark-gfm is 0.29.0.gfm.13 through the `cmarkgfm` 2025.10.22 binding, with wheel hashes recorded, not the pinned executable (Q-F335-2).
- **Grammar, scope, compatibility mode**: CommonMark emphasis grammar, flanking, the rule of three and `_` intraword rules, with zero, one and many spans at a boundary, nested spans and HTML-split runs, covered exhaustively by the harness.
- **Public API of a published crate**: no signature changes. Output changes as Semver states, and the sprint union's `cargo publish --dry-run` already runs.
- Not triggered: no OOXML parser or serializer, unit, layout, crate edge, trait, generic, module, file, flag or binding change. `Form` is a private enum in the existing file.

## Hash harness

Unchanged. The harness hashes DOCX parts, PNG and PDF (`scripts/hash_harness.py:30-48`), none of which the Markdown writer produces. On the revision 3 prototype, `python3 scripts/hash_harness.py --check` reported 49 entries matching (`DESIGN/r3/logs/fix-hash-harness.log`), as on revision 2. `generate_all_samples` also writes a `.md` per sample (`crates/rdocx/examples/generate_all_samples.rs:88-91`). All seven are byte-identical between the predecessor and the revision 3 prototype (`DESIGN/r3/logs/samples-compare.log`, against `DESIGN/out/samples-pred/`), as they were for revisions 1 and 2, so no sample holds a shape rule 5 changes. They hold 36 lines with `**` emphasis and no `****` run, no `__` and no `<strong>`, `<em>` or `<del>`, so no difference is declared.

## Timing

`render_inline` runs per piece and per boundary, not per character, and the change makes it one pass over a paragraph instead of one per segment. The fallback can move a span at most twice, and a moved span rechecks at most the boundaries it covers, each lying inside at most three spans, so the work is linear in boundaries. Rule 3 adds one list of at most three characters per `delimiters_hold` call. Rule 5 gathers a paragraph's segments before writing them, the same pieces in the same order, so it adds no per-character work and leaves the timing control's shape, which holds no hyperlink, unchanged. Control: one paragraph of N bold simple fields, each after plain `a&` and before bold `b` or `&`, so every field edge is a hard boundary, timing only `Document::to_markdown`, best of five, debug build (probe `time` mode). In revision 1 on a quiet machine the predecessor took 0.316, 0.815 and 2.478 s for N of 2000, 4000 and 8000, and the prototype 0.323, 0.822 and 2.653 s (`DESIGN/logs/time-pred-debug.log`, `time-fixU-debug-2.log`). Both grow by the same factor per doubling, so the superlinear term predates this story and lies outside `render_inline`. In revision 2 the machine ran at a load average between 38 and 120, so the back-to-back runs (`DESIGN/r2/logs/time-fix.log`, `time-pred.log`, `time-fix-2.log`) only confirm the output: the revision 2 prototype writes the same bytes as revision 1's on this shape, FNV 4555f8a1 at N of 8000. To cancel the load, separate predecessor and prototype binaries were run interleaved three times at N of 4000 and 8000 (`DESIGN/r2/logs/time-interleaved.log`). The prototype was no slower in any round: 1.87 against 2.18 s, then 1.09 against 1.18 s, then 1.02 against 1.05 s at 4000, and 3.66 against 5.60 s, then 3.20 against 3.47 s, then 3.08 against 3.10 s at 8000.

## Implementation checklist

- [x] Re-pin the claim Base by content as Dependency readiness states. F-X330 is done
- [x] Predecessor RED with only the new test added, own target
- [x] Product as `DESIGN/r3/probes/f335-fix.diff`, the narrowed form adopted under Q-F335-5 and the revision 3 hyperlink rule
- [x] Move the five A3 expectations
- [x] GREEN, then K1 to K16 with sha256 and verified restore
- [x] The cmark-gfm leg, the exhaustive harness and the zero-width sweep with the custody probe, harnesses, judges and scripts, logs in custody
- [x] Controls, fmt, clippy, prose check
- [x] The HLD 10 sentence, and confirm the INT applied the HLD 14 changes
- [x] Independent `/microscope` review
- [x] Labelled behaviour commit `F-X335, keep bold and italic markers working next to punctuation and fields in Markdown conversion`, with `Tests,` and `Harness, unchanged` trailer lines and a body line naming the two rendering fixes and three consistency moves among the expectations

## Contract closure

Every promised behaviour has an entry point and an A-ID: emphasis beside every neighbour class in every holder (A1, A4, A10), the close and reopen shape (A2, A7), the carried opener (A7, A10), text around a hyperlink that writes nothing (A7, A11), owner boundaries kept (A3), unchanged ordinary output outside former HTML fallbacks (A5, A8), importability (A6) and existing controls (A9). The fallback order, the `_` rules, the hard boundary, the close and reopen rule, the carried opener and the hyperlink rule are each stated once, in Approach and Behavior contracts. No public signature, cached projection, numeric conversion or XML placement is involved. The timing control is recorded. The plan is approved. Local implementation is reviewed, while final sprint acceptance remains pending.

## Open questions

| ID | Affected F-IDs and A-IDs | Decision and recommendation | Status and answer/source |
|---|---|---|---|
| Q-F335-1 | F-X335 A3, A5, A6, A7, K5, HLD 10, HLD 14 | The fallback where `*` cannot flank: `_` before HTML, or HTML only (option A) | Answered: the `_` rung before HTML, accepted by the INT on 2026-11-14 |
| Q-F335-2 | F-X335 A1, A4, A10, Test plan oracle rows | The cmark-gfm leg through the `cmarkgfm` binding of library 0.29.0.gfm.13, not the pinned executable (sha256 f05a86b6) | Answered: the binding is this story's cmark-gfm leg, accepted by the INT on 2026-11-14. It is rerun at the final gate, and the pinned executable leg is restored when the executable is back in custody |
| Q-F335-3 | F-X335 HLD 14 | The backlog's flanking sentence | Answered: corrected at approval as HLD impact states, title kept, by the INT on 2026-11-14 |
| Q-F335-4 | F-X335 K7, K8 | Keep or drop the `_` enclosing check and the inner-boundary recheck | Answered: keep both, by the INT on 2026-11-14. The Test matrix records where each differs in output |
| Q-F335-5 | F-X335 A7, A10, C11, K13 | The D1 repair as ruled carries every earlier opener. This plan narrows it to openers from runs that also closed, the narrower rule the review invites. Both are GREEN everywhere. The narrowed form changes 0 to 916 outputs per space against revision 1, the full form 34,216 to 97,988, mostly adding HTML where revision 1 read correctly. Recommended: the narrowed form. The full form is one condition away and measured | Answered: narrowed form, adopted by the claude INT on 2026-11-14. The full-form measurement stays in custody |
| Q-F335-6 | none in F-X335 | Two code spans that touch, such as `HTMLCode` runs in two owners, are written `` `c``c` `` and read as one span with literal backticks in both builds and both validators. Found by contract pass 1, outside this story | Answered by F-X337, "Keep adjacent code runs as separate code spans in Markdown conversion", registered in `docs/hld/14-development-backlog.md` at 90575e47 and depending on F-X335. No F-X335 change |
| Q-F335-7 | F-X335 A12, Semver, F-X344 | Some outputs around an owner that writes nothing take inline HTML emphasis where revision 2 wrote Markdown the importer read, 13,404 such paragraphs in space l, which lose a mark on `Document::from_markdown` today | Answered: the trade is accepted by the INT on 2026-11-14, because F-X344, "Import the inline HTML emphasis that Markdown conversion writes", registered at 24ad2986 after F-X335, makes that round trip keep the formatting. A12 pins today's import until F-X344 moves it |

## INT approval, 2026-11-14

The claude INT approves revision 4 (sha256 80237d84) after 4 independent design contract passes, the last with 0 defects, 0 smells and 1 nitpick (`.claude/reviews/F-X335-design-contract-pass-4.md`). Pass 2 was halted against revision 2 at the INT's request when the F-X337 harness found the empty-hyperlink defect, and records only what it had observed. The evidence paths `DESIGN/`, `logs/`, `probes/`, `r2/`, `r3/` and `r4/` in this plan are relative to `~/rdocx-temp-custody-20261112/s961-f335-design-1/`, where revisions 1 to 3 are also kept. The INT rulings recorded across the passes stand: the narrowed D1 form (Q-F335-5), adjacent code spans and the empty code-styled run in F-X337 (Q-F335-6), and the import trade accepted because F-X344 makes the importer read the inline emphasis the writer emits (Q-F335-7). At approval the INT applies the pass 4 nitpick by widening the F-X337 backlog entry to the empty code-styled run. The implementation pins to the canonical Base at claim and records any drift.

## INT clarification, microscope pass 1 scope, 2026-11-14

Recorded by the claude INT from microscope pass 1 (`~/rdocx-temp-custody-20261112/s961-f335-impl-1/reviews/F-X335-microscope-pass-1.md`, 2 defects, 1 smell and 4 nitpicks). Every finding is fixed inside this story, because the story's acceptance covers every neighbour class and the diff regresses some of these cases.

- D1. `Flank::of` reads U+000B, U+0085, U+2028 and U+2029 both ways, as whitespace for pulldown-cmark and as an ordinary character for cmark-gfm, so a delimiter run beside one of them is emitted only in a form both validators read as emphasis, or falls back as the plan allows. A leg covers each character on both sides of bold, italic and strikethrough, including `**a**__b__` followed by U+2028 and the bold strikethrough `€` case the review cites, and a mutant that restores the single reading must fail.
- D2. Letters that are alphabetic in Rust but symbols (So) in Unicode, the circled and squared letter ranges from U+24B6 and from U+1F130, are read both ways too, as an alphanumeric and as punctuation, with a leg such as `a**Ⓐ**a` and a mutant.
- The harness spaces gain both character classes as neighbours, and the sweeps and mutant screens are rerun in both validators. Every exotic regression the review lists must read correctly.
- S1. A committed leg holds a hyperlink whose only content is an empty complex field or an empty insertion, which writes `*a*_b_`, and K16 must fail it.
- Nitpicks 1 to 4. The `render_inline` documentation names the `_` step, the empty-piece comment names every zero-width owner, the `delimiter_character` alias is removed, and the A12 pin checks which `a` keeps its bold.
- The pinned cmark-gfm wheel copies are kept in custody, so later passes do not depend on another story's scratch.

## Codex reconciliation of the approved microscope clarification

The 57ab2f54 clarification already approves D1, D2, S1 and the four nitpicks inside this story. This section reconciles their evidence and Semver wording without changing that approved behavior. Original revision4 prototype observations above remain historical and are not relabelled as executions of the extended test.

| ID | Input and observable contract | Local evidence | Final evidence |
|---|---|---|---|
| A13, D1 | The four differing whitespace characters beside bold, italic and strikethrough, including the review's named forms, work under both class readings | Extended body test, actual fixed GREEN and Base RED, K17 must fail its modelled reading and exact forms | Actual cmark-gfm and both sweep readers, including spaces u/v/w |
| A14, D2 | Circled and squared letters use forms that both readers treat as emphasis, including ordinary-run shapes such as a bold circled letter between letters | Extended body test, actual fixed GREEN and Base RED, K18 must fail the pulldown reading | Actual cmark-gfm and both sweep readers, including spaces u/v/w |
| A15, S1 | A hyperlink holding only an empty complex field or empty insertion is an owner boundary that writes nothing, with a span per side | Extended body test, K16 must fail the committed S1 legs | Zero-width sweep and final integrated regression union |

The current extended body has22800cases. The first successor run compiled and found a fixture alignment error: five whitespace-only cases have no CommonMark Paragraph event. Reading each written case separately preserves positions and still compares its actual character/mark vector. The repaired test and five controls pass6. The exact same test on claim Base910eddaa fails7121 of22800cases, with5controls passing, in /private/tmp/s961-f335-codex-logs/red-body-2.log. The earlier red-body.log ran only5controls after an insertion setup error and is explicitly invalid RED evidence. The fixture error and both setup attempts remain preserved.

The product is9bb2300a, unchanged by that test repair. Default-profile controls passed rdocx-html15/9/1, library26, regression43 and CLI129, fmt and strict clippy. Seven Markdown samples are byte equal to predecessor, prose has0violations,26adapters are in sync, and the actual hash check reports49entries matching. Exact source hashes and logs are in /private/tmp/s961-f335-codex-logs and the immutable intermediate custody snapshot s961-f335-impl-1/codex-takeover-1.

The completed default-profile inline spaces have0failures in both readers. Their document campaign was stopped to use an identical optimized semantic profile across all fixed, prior and Base variants. Default partial logs/dumps are retained. The complete successor campaign is /private/tmp/s961-f335-codex-opt1-logs, with TEST_OPT_LEVEL1 and DEV_OPT_LEVEL1, no timing/RSS/native claim. The completed successor has all14 spaces passing both readers,28 zero-failure results, with exact original8-space differences and actual Base/p1 RED witnesses. SWEEPS-VERIFIED.json authenticates counts, hashes and source restoration. K1toK18 all compiled and ran the actual extended body block. K8 is equivalent as approved, and the other17 fail actual body or exact-form assertions. K16 fails6S1 cases, K17 fails864 modelled-reading cases and K18 fails667 pulldown cases. MUTANTS-VERIFIED.json authenticates those observations. Cleanup-only zsh NOMATCH errors left dumps intact and changed no source or semantic result. The independent pass2 reports0defects,0smells and0nitpicks, including4949 fresh focused cases passing both actual readers. All final riders remain pending.

## Approved local provider-prefix gate

Under the user's explicit instruction to prepare, integrate and checkpoint F-X335, the Codex INT approves a genuine LOCAL provider gate: the extended markdown_emphasis_reads_as_emphasis_beside_every_neighbour regression and its five named controls, scoped fmt/clippy, and a clean independent microscope over the final feature source. The regression has an actual Base RED and fixed GREEN and does not depend on an unavailable native oracle.

Only after that local gate, the required mutant/sweep evidence and zero-defect, zero-smell, zero-nitpick microscope are complete may the reviewed implementation be prepared and integrated. The source integration must be an ancestor of every consumer Base. The bounded provider checkpoint may then set existing run state completed and BACKLOG/CURRENT_SPRINT done with owner cleared, while this plan remains approved and all named final sprint oracle, pinned-executable, Python/binding, hash and full-union riders remain pending. AS_BUILT and SPRINT_TRACKER wait for actual final acceptance. No final oracle or delivery completion is inferred from the provider checkpoint.

## Local preparation checkpoint

The local checklist is complete, including the labelled behavior commit prepared from this frozen product/test/HLD. The independent pass2 reviewed tracked diff22709505 and the exact product9bb2300a. Preparation changes only these factual plan records, review files and the structured handoff. No product, test or HLD intent changed after review. Final cmark-gfm binding and pinned-executable, full integrated verification, Python/binding and risk-union checks remain pending. This approved plan is not final delivery completion.
