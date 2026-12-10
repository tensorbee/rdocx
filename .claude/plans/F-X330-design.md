# F-X330, Keep document text literal in Markdown conversion

**Status**: completed
**Sprint**: S96.1
**Size**: S
**Depends on**: F-X324
**Test gate**: regression

Draft revision 4 of 2026-11-13, written under `/design F-X330 --draft`. The user registered this story under Q-S961-INT-40 as "Escape carriage returns and table delimiter rows in Markdown conversion" (`docs/hld/14-development-backlog.md:9550-9558`, intake `docs/sprints/CURRENT_SPRINT.md:357-359`), from F-X324 design contract pass 1, S1. The INT retitles it to the heading above in every carrier at approval (pass 2, S2). Every citation is pinned to canonical `sprint/s96.1` at 7b318d85 unless it names a custody file. F-X324 is integrated there (1b57631f, checkpoint 3db45a63), and its `crates/rdocx-html/src/markdown.rs` (e9cfebf4), `lib.rs` (6ddcab07) and `crates/rdocx/tests/regression_test.rs` (e0a7a363) equal the layered predecessor the earlier revisions ran on, so their runs still stand. `DESIGN/` is the custody directory `~/rdocx-temp-custody-20261112/s961-f324-f327-design-1/`, `F330/` its `f330/` subdirectory with revision 1's runs, and `F330/r2/`, `F330/r3/` and `F330/r4/` the later revisions'. Revision 4 ran on a `git archive 7b318d85` export with no layering, its predecessor being canonical itself, own target, toolchain 1.97.1, `--locked --offline --jobs 2`, `RUST_MIN_STACK=8388608`. Both directories were removed with `rm -r` afterwards. The stale revision 3 run copies `F330/r3/proto/regression_test.f330r3.rs` and `integration.f330r3.rs`, which rustfmt rejected and the plan never named, are deleted, so the custody artifacts are the ones the Test plan names.

Revision 4 answers design contract pass 3 (`DESIGN/F-X330-design-contract-pass-3.md`, 1 defect, 1 smell, 1 nitpick) by finding ID. The INT adopted the reviewer's rulings. Revision 3 is kept as `F330/r4/F-X330-design.rev3.md` (sha256 0ce21396), with its finding table for pass 2, revision 2 as `F330/r3/F-X330-design.rev2.md` (sha256 6701611b), with its table for pass 1, and revision 1 as `F330/r2/F-X330-design.rev1.md` (sha256 d99f9fa6).

| Finding | Where answered | How |
|---|---|---|
| D1 | Approach "Where text opens a block" and "Whitespace before a hyperlink", A16, C19, K18 | `opens` governs only a paragraph's first line. A later segment opens a block when `opens_block(out)` says so, and `escape_open_indent` uses `(start == 0 && opens) \|\| (start > 0 && opens_block(..))`, so a list item's line after a blank line is covered. Legs for a bullet item `a`, page break, `    code`, and a bullet item `a`, two breaks, `    `, hyperlink. K18 restores revision 3's gating |
| S1 | Approach "References", Behavior contracts, A17, C20, C21, K19, K20, Omitted axes | `reference_text` returns what each item writes: run text, a field's stored display, the character a tab, break or special character writes, and nothing for a symbol, note or comment reference, an empty field or a drawing. The field display arm looks ahead into the rest of the field and the content after it. Legs for `&l` and `t;` around an empty field, a comment reference and a symbol, across runs and in one run, and for both complex field directions. K19 restores `" "` for items that write nothing, K20 judges a field segment alone. The residual is removed |
| Nitpick | Header, Dependency readiness | Re-pinned to 7b318d85, F-X324 done at checkpoint 3db45a63, F-X332 named |

## Problem

The shared `rdocx-html` Markdown writer does not show some document text as written:

- It escapes a block marker only at the start of a line it finds by splitting on line feeds (`crates/rdocx-html/src/markdown.rs:459-484`). CommonMark also ends a line at a carriage return alone and at a carriage return followed by a line feed, and a `w:t` holding `&#13;` keeps the character (`crates/rdocx-oxml/src/text.rs:10009`).
- A GFM table needs only a pipe row followed by a delimiter row, and the writer escapes neither a leading `|` nor a leading `:`.
- A line that opens a block with four columns of leading whitespace is an indented code block, and the writer writes such whitespace as it is, in plain text, before a hyperlink and inside a list item after a blank line.
- A CommonMark entity or numeric character reference in document text, such as `&lt;`, `&#60;` or `&copy;`, is written raw and decoded on render (`push_escaped`, `markdown.rs:686-692`, and `push_link_destination`, `markdown.rs:656-671`).
- Headings and table cells, which must stay on one line, let a raw line ending through, including in a quoted heading (`markdown.rs:289`, `:318`, `:369`, `:1205`).

So document text can become a heading, a list, a table, a code block or a different character. `<` is always escaped, so no HTML is injected, but the output no longer shows the document's text.

Predecessor RED with the pinned pulldown-cmark 0.13.6 (`crates/rdocx/Cargo.toml:43`), using the importer's own options `ENABLE_TABLES | ENABLE_STRIKETHROUGH` (`crates/rdocx/src/html.rs:588`), each written through `Document::to_markdown`, the function Python and WASM `to_markdown` call (`F330/r4/logs/pred-body.log` on canonical 7b318d85, earlier `F330/logs/probe-base.log`, `F330/r2/logs/pred-body.log` and `F330/r3/logs/pred-body.log`, and the pass 2 and pass 3 reviewers' independent probes):

| Case | Document text | Markdown written | pulldown-cmark reads |
|---|---|---|---|
| Pipe table | `a\|b`, `<w:br/>`, `\|-\|-\|` | `a\|b  \n\|-\|-\|` | table |
| Colon, full, spaced, indented delimiter rows | `:-\|-:`, `\|:-\|-:\|`, ` \| - \| - \|`, four spaces or a tab then `:-\|-:` | unescaped | table (pandoc 3.11 also for the indented ones) |
| Lone CR, CR at the start, CR then setext | `safe&#13;# heading&#13;- item`, `&#13;# heading`, `Title&#13;===` | unescaped | paragraph, heading, list. Heading. Heading |
| CR, CRLF, LF delimiter rows | `c\|d&#13;:-\|-:`, `c\|d&#13;&#10;:-\|-:`, `c\|d&#10;\|-\|-\|` | unescaped | table each |
| Paragraph led by a tab, by four spaces | `<w:tab/>Tabbed paragraph`, `    Spaced paragraph` | as written | code |
| Indentation after a blank line | two `<w:br/>`, `&#13;&#13;`, `&#10; &#10;` or a page break, then `    code` or a tab | as written | paragraph, code |
| Whitespace before a hyperlink | a tab or four spaces, then a hyperlink, also after two `<w:br/>`, `&#13;&#13;` or a page break | `\t[link](https://example.com/)` and so on | code (pass 2, D1) |
| References | `a &#60;b&#62; c &lt;y&gt; &#x3C; &copy;` (XML `&amp;#60;` and so on) | as written | `a <b> c <y> < ©` |
| Reference across runs | `x &` then `lt; y` in the next run | `x &lt; y` | `x < y` |
| Reference around content that writes nothing | `x &l`, then an empty complex field, a comment reference or a symbol, then `t; y`, across runs and with the symbol in one run | `x &lt; y` | `x < y` |
| Reference into or out of a complex field | `x &` then a field result `lt;`, and a field result `x &` then `lt; y` | `x &lt;`, `x &lt; y` | `x <`, `x < y` |
| List item page break, or whitespace before a hyperlink after a blank line | bullet item `a`, page break, `    code`, and bullet item `a`, two `<w:br/>`, `    `, hyperlink | `- a\n  \n  ---\n  \n      code`, `- a  \n    \n      [link](...)` | code inside the item (pass 3, D1) |
| Tab-led reference | `<w:tab/>&#9;x` | `\t&#9;x` | code |
| Reference in a URL | link to `https://example.com/?q=&lt;` | `(https://example.com/?q=&lt;)` | destination `?q=<` |
| Cell with CR, with LF | `x&#13;# y`, `p&#10;q` | the row breaks | table lost |
| Heading with CR, quoted heading with CR or a break, heading with a page break | `Title&#13;- item`, the same in a `Quote` paragraph with `w:outlineLvl`, `Title`, `<w:br/>`, `more` there, `a`, page break, `b` | `# Title\r- item`, `> # Title\r- item`, `> # Title  \n> more`, `# a\n\n---\n\nb` | heading then list, quote ends early, heading then paragraph, heading then rule |

`AT&T`, `a & b` and `&foo` without `;` are not references and render as written. The F-X324 story helper gives the same output for the same texts, because it composes the same steps. The CLI story test is RED on the predecessor in four places, including the part name `/word/h&lt;b&gt;.xml`, which renders as `/word/h<b>.xml` (`F330/r4/logs/pred-cli.log`).

## Spec reference

- `docs/hld/10-bindings-spec.md`, "Word chart text export", lines 5241-5247, where Rust `to_markdown_with_diagnostics` and the string `to_markdown` are defined, and line 5286, "Markdown cells escape pipes and syntax".
- `docs/hld/10-bindings-spec.md`, the opening paragraph, line 3, "Body Markdown remains separate from related-story text."
- `docs/hld/10-bindings-spec.md`, "CLIs", line 4673, `convert` Markdown stories, which F-X324 routes through `escape_markdown_text`.
- `docs/hld/12-testing-strategy.md:5511-5513`, which validates Markdown with cmark-gfm limited to tables and strikethrough, the target dialect.
- `docs/hld/10-bindings-spec.md`, "Presentation semantic text export", lines 5309-5319, the PowerPoint Markdown rule, as the workspace's other Markdown writer and a rejected-alternative reference.

## Approach

### The choice

All changes are in `crates/rdocx-html/src/markdown.rs`, the one writer behind body Markdown, Python and WASM `to_markdown`, and CLI stories and part names through F-X324's `escape_markdown_text`.

1. **Line endings.** `escape_block_starts` finds lines at `\r\n`, `\r` and `\n`, each kept as written, and applies the line-start rule to every line.
2. **Delimiter rows.** A line holding only `|`, `-`, `:`, spaces and tabs, with at least one `|` and one `-`, has its first non-whitespace character escaped, so its cells cannot all match `:?-+:?` and no table forms.
3. **One-line constructs.** A heading line and a table row write every hard break and raw `\r\n`, `\r` and `\n` as `<br>`, and a page break as a space, through one `one_line` helper. It is used at the three heading sites (`markdown.rs:289`, `:318`, `:369`) and in the cell writer (`markdown.rs:1205`), which no longer replaces page breaks itself.
4. **Indented code.** A line that opens a block, at the start of text written where a block opens or after an empty or whitespace-only line, with leading whitespace reaching four columns (a tab advancing to the next multiple of four) and other content, has its first whitespace character written as `&#32;` or `&#9;`. The reference is not whitespace for block parsing and decodes to the same character.
5. **References.** An `&` is written `\&` when the text after it would make CommonMark decode a reference: `#` and 1 to 7 digits, `#x` or `#X` and 1 to 6 hex digits, or a letter followed by letters or digits, each ending in `;`. Every other `&` stays raw.

### Where text opens a block

`escape_block_starts` takes an `opens` flag for its first line. Every later line opens a block exactly when the line before it is empty or whitespace only. `collect_paragraph_text` takes `opens` and passes it to `push_inline` and `push_inline_segment`. `emit_paragraph` passes `true` for a plain or quoted paragraph, which keeps its edge whitespace (`markdown.rs:410`), and `false` for a heading or a list item, whose first line is trimmed and follows a marker (`markdown.rs:289`, `:318`, `:369`, `:397`). The cell writer passes `false`, because a cell is one line. `opens` governs only that first line. A later plain segment, the text after a page break, opens a block when the text written before it ends at a line ending after a blank line (`opens_block`), in every kind of paragraph. Inside a list item such a line opens a block at the item's content column, because the writer prefixes it with that column (`markdown.rs:397-408`), so four further columns would be code. In a heading or a cell `one_line` keeps the text on one line, and a reference there renders as the same character, so the rule is harmless. Link text follows its `[`, so a link segment never opens one. `escape_markdown_text` and the chart title writer pass `true`. Escaping runs before the writer adds quote and list prefixes.

### Whitespace before a hyperlink

A link change starts a new segment. When a paragraph's leading tab or spaces sit in the plain segment before a hyperlink, that segment's line holds only whitespace, which cannot be code on its own, and rule 4 leaves it. Once the next segment puts content on the same line, the line is code. `push_inline_segment` therefore calls `escape_open_indent(out, opens)` before it appends a segment that puts content on the current line, a link segment always and a plain segment whose first line has non-whitespace. `escape_open_indent` looks at the last, unterminated line of `out`. That line opens a block when it is the paragraph's first line and `opens` is true, or when it follows a line ending after a blank line, `(start == 0 && opens) || (start > 0 && opens_block(&out[..start]))`. When it opens a block, holds only whitespace and reaches four columns, its first whitespace character becomes `&#32;` or `&#9;`. Revision 3 gated both paths on `opens` alone, which is false for a list item, so a list item's page break or whitespace before a hyperlink after a blank line still made code (pass 3, D1). K18 restores that gating.

This is the reviewer's option (b). Option (a), writing the reference on any unterminated whitespace-only last line that opens a block, is one condition shorter in code but larger in output. It was prototyped (`F330/r3/proto/markdown.optA.rs`). It also writes the reference on whitespace-only paragraphs and trailing lines, moving a second existing `rdocx-html` expectation (`fx203_markdown_preserves_literal_whitespace_field_break_and_source_boundaries`, the ` \t ` case, `&#32;\t ` instead of ` \t `) and the new `WSONLY` control (`F330/r3/logs/optA-rdocx-html.log`, `optA-body.log`). A whitespace-only line is a blank line and never code, so (b) changes only what must change. Both close the five hyperlink shapes.

### References

The trigger is the INT's rule from pass 2. The name pattern is a superset of the HTML5 entity names, and an extra `\` before a non-name such as `&foo;` renders identically, so no name table is needed. It is applied:

- in `push_escaped`, which now takes the text after the character (`rest`), for run text, alt text, field display text, chart titles and cells, and `escape_markdown_text`.
- in `push_link_destination`, where CommonMark also decodes references.
- not in code spans, which CommonMark does not decode. The `HTMLCode` path writes them raw, as before.

Run text is judged with lookahead into the rest of the run and the paragraph's following runs, through `push_escaped_text` and the `following` text `collect_paragraph_text` passes to `collect_run_pieces`. The lookahead reaches `REFERENCE_REACH`, 32 characters, the longest HTML5 entity name and its `;`. It reads what each content item actually writes, through `reference_text`:

| Content | Lookahead text | Why |
|---|---|---|
| `Text`, `DeletedText` | the text | written as is |
| `Field` | its stored display, all segments | written as its cached result |
| `Tab`, positional tab | `\t` | written as a tab, which ends a reference |
| `Break`, carriage return | `\n` | written as a line break |
| No-break hyphen, soft hyphen | `\u{2011}`, `\u{00ad}` | written as that character |
| `Symbol`, `FootnoteRef`, `EndnoteRef`, `CommentReference` | nothing | written as nothing, so the text on either side joins |
| `Drawing` | nothing | an image is written only when its bytes resolve. Counting it as nothing can only escape an `&` that did not need it, which renders the same |

A field's display is judged the same way. Each display segment's `&` looks ahead into the field's later segments, then into the content after the field and the following runs (`reference_ahead`). So `&` before a field result `lt;`, and a field result `&` before text `lt;`, are both caught, as is `&l` and `t;` around an empty field, a comment reference or a symbol, across runs or within one run. Following text is gathered only for a run or field that holds an `&`. Alt text and chart text are judged within their own text, which no other content can continue.

The `&` escape runs on document text, per character, before `escape_block_starts` inserts its own `&#32;` or `&#9;`. So a tab-led paragraph whose text continues with a literal `&#9;x` is written `&#9;\&#9;x`, the first reference the writer's and the second the document's.

### The product change

The whole prototype is `F330/r4/proto/f330r4-fix.diff` (sha256 5b067c38) against canonical `markdown.rs` (e9cfebf4), rustfmt-clean, giving `markdown.rs` sha256 2630457f. In outline, beyond revision 2's `escape_block_starts`, `escape_line_start`, `opens_block` and `one_line`:

```rust
fn indent_columns(line: &str) -> usize; // a tab to the next multiple of four
fn indent_reference(line: &str) -> &'static str; // "&#9;" or "&#32;"
fn escape_open_indent(out: &mut String, opens: bool); // option (b)
fn starts_reference(rest: &str) -> bool; // the rule 5 trigger
const REFERENCE_REACH: usize = 32;
fn push_escaped(text: &mut String, character: char, rest: &str);
fn push_escaped_text(out: &mut String, text: &str, following: &str);
fn reference_text(content: &RunContent) -> Cow<'_, str>; // what the item writes
fn reference_ahead<'a>(contents: impl Iterator<Item = &'a RunContent>, following: &str) -> String;
fn run_has_ampersand(run: &CT_R) -> bool;
fn collect_run_pieces(run, styles, images, pieces, following: &str);
fn one_line(text: &str) -> String; // PAGE_BREAK to " ", then <br>
```

`reference_ahead` takes an iterator in two instantiations, a run's later contents and the paragraph's later runs flattened. All are private. No public signature, module or file changes. `escape_markdown_text` keeps its F-X324 signature.

### Semver

No public signature changes. Body Markdown changes only for text that holds a raw CR, a raw line ending or page break in a heading or cell, a delimiter-shaped line with a pipe, four columns of whitespace on a line that opens a block, or an `&` that starts a reference. Python `Document.to_markdown`, WASM `to_markdown` and CLI `convert --to md` output change in exactly those cases, a patch-level fidelity fix.

## Consumer map

| Rule | Entry points and outputs | Shared provider and caller policy | Lifecycle stages compared |
|---|---|---|---|
| Block markers after every line ending, delimiter rows, indented code | `rdocx_html::to_markdown`, `to_markdown_with_charts` (`crates/rdocx-html/src/lib.rs:126-133`), `Document::to_markdown` and `to_markdown_with_diagnostics` (`crates/rdocx/src/document.rs:54721-54726`), Python `Document.to_markdown` (`crates/rdocx-py/src/document.rs:13705`), WASM `to_markdown` (`crates/rdocx-wasm/src/lib.rs:103`), CLI `convert --to md` | `escape_block_starts`, `escape_line_start`, `escape_open_indent`, with the `opens` choices above | Predecessor against fix on one document, read by pulldown-cmark |
| One-line headings and cells | Same | `one_line`, at the three heading sites and the cell writer | Same |
| References shown as written | Same, link destinations included | `push_escaped` with `rest`, `push_escaped_text`, `push_link_destination` | Same |
| Story text and part names get all of it | CLI `convert --to md` stories | `escape_markdown_text` (F-X324), `opens` true | CLI story test, predecessor against fix |
| Real tables, chart tables, code spans unchanged | `emit_table`, `emit_chart_table`, `HTMLCode` runs | Rows and code written directly | Existing `fx203_markdown_nonempty_table_ends_the_previous_list`, `fx281_chart_*`, the `fx217` round trips |
| Markdown import of the output | `Document::from_markdown` | pulldown-cmark with the same options | The body test parses the output with those options |
| Excluded | rpptx Markdown | Its own writer and rule (`docs/hld/10-bindings-spec.md:5309-5319`) | Inventory only |

## Behavior contracts and evidence

The target dialect is CommonMark plus GFM tables and strikethrough, as the importer reads it with pinned pulldown-cmark 0.13.6 (`crates/rdocx/src/html.rs:588`) and as `docs/hld/12-testing-strategy.md:5511-5513` validates it. Dollar math, bare URL and email autolinks, definition lists and superscript are out of scope. The importer does not enable them, and escaping `$` would change every price in the samples.

| Surface or placement | Exact behavior and boundary examples | Primary source identity and location | Local discriminator or pending evidence |
|---|---|---|---|
| Line endings | `\r\n` is one ending, `\r` and `\n` one each, each written as found. `"safe\r# heading\r- item"` gives `safe\r\# heading\r\- item`, `"\r# heading"` gives `\r\# heading`, `"Title\r==="` gives `Title\r\===`. A trailing ending leaves an empty last line, which gains nothing | CommonMark line endings | A1, A2 |
| Delimiter-shaped line | After any spaces and tabs, only `\|-: \t`, with at least one `\|` and one `-`. One backslash before the first such character. `\|-\|-\|` gives `\\\|-\|-\|`, `    :-\|-:` gives `    \\:-\|-:`. `:-:`, `\|-- note --\|` and `\| not a table` are unchanged | GFM delimiter row grammar | A3, A4 |
| Line that opens a block | Leading spaces count one column, a tab advances to the next multiple of four. At four columns, a line with other content has its first whitespace character written `&#32;` or `&#9;`, and a whitespace-only line that a later segment gives content gets the same. `\tTabbed paragraph` gives `&#9;Tabbed paragraph`, `\t[link](...)` gives `&#9;[link](...)`. `   x` (three spaces), a whitespace-only paragraph and a heading or list item first line are unchanged | CommonMark indented code blocks and tab stops | A10, A11, A13 |
| Heading and cell | Every hard break and raw line ending is `<br>`, a page break is a space. `Title&#13;- item` gives `# Title<br>\- item`, in a quote `> # Title<br>\- item`. `a`, page break, `b` gives `# a b`. A cell `\|-\|-\|` gives `\| \\\|-\\\|-\\\| \|`, which GFM unescapes to `\|-\|-\|` | `markdown.rs:289`, `:318`, `:369`, `:1205` | A5, A7 |
| `&` | `\&` where the text after it is `#` and 1 to 7 digits, `#x` or `#X` and 1 to 6 hex digits, or a letter then letters or digits, each then `;`. `&#60;` gives `\&#60;`, `&lt;` gives `\&lt;`, `&copy;` gives `\&copy;`. In a URL `?q=&lt;` gives `?q=\&lt;`. Raw elsewhere: `AT&T`, `a & b`, `&foo`. Code spans untouched. A reference split across runs, around content that writes nothing, or into or out of a field's display is caught within 32 characters | CommonMark entity and numeric character references | A14, A15 |
| Ordinary text | Unchanged. `A \| B and ratio 1:2 - ok`, `\| not a table`, `:) smile`, `a&#13;&#13;b`, `AT&T` | Same | A6, A14 |

## Dependency readiness

The backlog declares `**Depends on**: F-X324` (`docs/hld/14-development-backlog.md:9554`). `docs/sprints/BACKLOG.md:912` and `docs/sprints/CURRENT_SPRINT.md:70` read `pending`. F-X324 is `done` (`docs/sprints/BACKLOG.md:906`, `docs/sprints/CURRENT_SPRINT.md:63`), integrated at 1b57631f with its local provider checkpoint at 3db45a63, so the dependency edge is satisfied for implementation. Its integrated `markdown.rs`, `lib.rs` and test files are this story's predecessor, and revision 4 ran on canonical 7b318d85 directly. No other S96.1 story is registered against `crates/rdocx-html/src/markdown.rs`: F-X320 (`document.rs` story editor), F-X321, F-X322, F-X325, F-X326, F-X327 (`field.rs`), F-X328, F-X329 (`template.rs`) and F-X332, registered since revision 3, which concerns CI gate jobs (`docs/hld/14-development-backlog.md:9570`). The intake (`docs/sprints/CURRENT_SPRINT.md:357-359`) requires landing before the F-X321 claim. Re-pin at the claim Base by content: `escape_block_starts` still splits on `'\n'` only and takes no flag, `push_escaped` still takes one character, `escape_markdown_text` still calls them, the heading sites and the cell writer still replace only `LINE_BREAK`, and the `rdocx-html` test expectation in A9 still reads ` \t  **bold**   \n\n\n`.

## Acceptance criteria

Body fixture, built in code in the new rdocx test: two hyperlink relationships from `add_hyperlink_relationship`, `https://example.com/` and `https://example.com/?q=&lt;`, then one `Document::new()` paragraph per case with its run replaced through `OpcPackage` by the runs below, then `Heading1` paragraphs `Title&#13;- item`, `<w:tab/>Tabbed title` and `a`, page break, `b`, two `Quote` paragraphs with `w:outlineLvl` 0 holding `Title&#13;- item` and `Title`, `<w:br/>`, `more`, two `add_bullet_list_item` items holding `a`, page break, `    code` and `a`, two `<w:br/>`, `    `, hyperlink, and a 2x2 table whose cells hold `x&#13;# y`, `|-|-|`, `p&#10;q` and `v2`. The Markdown comes from `Document::from_bytes(..).to_markdown()`. The whole file is compared exactly, then parsed with pulldown-cmark under the importer's options, counting the paragraphs each case expects, the headings, quotes and list items, and reading the second header cell's text. Complex fields are written as `w:fldChar` begin, `AUTHOR` instruction, separate, the result runs and end.

| ID | Input or setup | Expected observation or refusal | Consumers | Local test | Final gate or pending evidence |
|---|---|---|---|---|---|
| A1 | `CR`, `CRLF`, `LEAD`, `SETEXT` | `safe\r\# heading\r\- item`, `safe\r\n\# heading\r\n\- item`, `\r\# heading`, `Title\r\===` | Body, Python, WASM | `markdown_line_endings_and_delimiter_rows_keep_document_text` in `crates/rdocx/tests/regression_test.rs` | none |
| A2 | Story `safe&#13;# heading&#13;- item` | `safe\r\# heading\r\- item` | CLI stories | `markdown_story_line_endings_and_delimiter_rows_keep_document_text` in `crates/rdocx-cli/tests/integration.rs` | none |
| A3 | `PIPE`, `COLON`, `FULL`, `SPACED`, `INDENT`, `TAB`, `CRTABLE`, `CRLFTABLE`, `LFTABLE` | `a\|b  \n\\\|-\|-\|`, `c\|d  \n\\:-\|-:`, `c\|d  \n\\\|:-\|-:\|`, `c\|d  \n \\\| - \| - \|`, `c\|d  \n    \\:-\|-:`, `c\|d  \n\t\\:-\|-:`, `c\|d\r\\:-\|-:`, `c\|d\r\n\\:-\|-:`, `c\|d\n\\\|-\|-\|` | Body | Body test | none |
| A4 | Story `c\|d&#13;&#10;:-\|-:` | `c\|d\r\n\\:-\|-:` | CLI stories | CLI test | none |
| A5 | Headings, quoted headings and table | `# Title<br>\- item`, `# Tabbed title`, `# a b`, `> # Title<br>\- item`, `> # Title<br>more`, and `\| x<br>\# y \| \\\|-\\\|-\\\| \|\n\| --- \| --- \|\n\| p<br>q \| v2 \|` | Body | Body test | none |
| A6 | `SPLIT`, `WSONLY`, `ORDINARY`, `LEADPIPE`, `NOTE`, `NOPIPE`, story `A \| B` | Unchanged: `a\r\rb`, `    `, `A \| B and ratio 1:2 - ok`, `\| not a table`, `a\|b  \n\|-- note --\|`, `abc  \n:-:`, `A \| B` | Body, CLI stories | Both tests | none |
| A7 | The body file under pulldown-cmark 0.13.6 with `ENABLE_TABLES \| ENABLE_STRIKETHROUGH` | Only the paragraphs each case expects, three headings, two quotes each holding a heading, and one table with one body row. No list or code block. The second header cell reads exactly `\|-\|-\|` | Importer's parser | Body test | none |
| A8 | Existing Markdown and exporter controls | Unchanged, except A9 | Body, tables, charts, round trips, CLI stories | Test plan list | Final gate |
| A9 | Existing `fx203_markdown_preserves_literal_whitespace_field_break_and_source_boundaries`, first case | Expectation moves from ` \t  **bold**   \n\n\n` to `&#32;\t  **bold**   \n\n\n` at `crates/rdocx-html/src/lib.rs:678`. The only existing expectation that moves | `rdocx-html` body writer | `F330/r2/proto/f330r2-rdocx-html-test.diff` (sha256 60ee1930) | none |
| A10 | `TABPARA`, `SPACEPARA`, `TWOBREAKS`, `CRCR`, `LFLF`, `CRCRTAB`, `LEADCODE`, `PAGEBREAK` | `&#9;Tabbed paragraph`, `&#32;   Spaced paragraph`, `a  \n  \n&#32;   code`, `a\r\r&#32;   code`, `a\n \n&#32;   code`, `a\r\r&#9;code`, `\r&#32;   code`, `a\n\n---\n\n&#9;b`, each read as paragraphs only | Body, Python, WASM | Body test | none |
| A11 | Story `a`, `<w:br/>`, `<w:br/>`, `    code` | `a\n\n&#32;   code` | CLI stories | CLI test | none |
| A12 | Seven harness samples | Markdown and every hashed artefact unchanged, including the 12 lines with a plain `&` | `generate_all_samples`, harness | Design evidence | Hash harness at final gate |
| A13 | `LINKTAB`, `LINKSPACE`, `LINKBREAKS`, `LINKCRCR`, `LINKPAGE` | `&#9;[link](https://example.com/)`, `&#32;   [link](https://example.com/)`, `a  \n  \n&#32;   [link](https://example.com/)`, `a\r\r&#32;   [link](https://example.com/)`, `a\n\n---\n\n&#32;   [link](https://example.com/)`, each read as paragraphs only | Body, Python, WASM | Body test | none |
| A14 | `REFS`, `AMP`, `TABREF`, `SPLITREF` | `a \&#60;b\&#62; c \&lt;y\&gt; \&#x3C; \&copy;`, `AT&T and a & b and &foo` unchanged, `&#9;\&#9;x`, `x \&lt; y` | Body, Python, WASM | Body test | none |
| A15 | `LINKREF`, and the story part name `/word/h&lt;b&gt;.xml` | `[query](https://example.com/?q=\&lt;)`, and the label `**header** (/word/h\&lt;b\&gt;.xml)` | Link destinations, CLI part names through `escape_markdown_text` | Body test, CLI test | none |
| A16 | Bullet items `a`, page break, `    code` and `a`, two `<w:br/>`, `    `, hyperlink | `- a\n  \n  ---\n  \n  &#32;   code\n- a  \n    \n  &#32;   [link](https://example.com/)`, read as one list whose two items hold paragraphs and no code block | Body, Python, WASM | Body test | none |
| A17 | `EMPTYFIELD`, `COMMENTREF`, `SYMRUNS`, `SYMRUN`, `FIELDAFTER`, `FIELDBEFORE` | `x \&lt; y` for `&l` and `t; y` around an empty complex field, a comment reference, a symbol run and a symbol in the same run, `x \&lt;` for `x &` before a field result `lt;`, and `x \&lt; y` for a field result `x &` before `lt; y` | Body, Python, WASM | Body test | none |

Predecessor RED, on canonical 7b318d85 with only the two new tests added: the body test fails at the exact equality, 4 passed and 1 failed with the `fx203_markdown` controls (`F330/r4/logs/pred-body.log`). Its first column shows every A1, A3, A5, A10, A13, A14, A16, A17 and the `LINKREF` leg raw, and the `CRLF`, `SPLIT`, `WSONLY`, `AMP`, ordinary and `# Tabbed title` legs equal to the expected output. The two list items are written `- a\n  \n  ---\n  \n      code` and `- a  \n    \n      [link](...)`. The CLI binary gives 128 passed and 1 failed, the new story test, with the part name, the CR, the delimiter row and the blank-line leg raw (`F330/r4/logs/pred-cli.log`). A6, A8 and A12 are controls equal on both. A9 is GREEN on the predecessor with its old expectation (`F330/r4/logs/pred-rdocx-html.log`, 15, 8 and 1 passed) and RED on the fix until it moves. Fixed GREEN: the body test 5 passed (`F330/r4/logs/fix-body.log`), CLI 129 passed (`F330/r4/logs/fix-cli.log`), `rdocx-html` with the moved expectation 15, 8 and 1 passed (`F330/r4/logs/fix-rdocx-html.log`).

Backlog promises: a lone CR can no longer start a heading or list (A1, A2, A7), a pipe row with a delimiter row can no longer form a table (A3, A4, A7), indentation can no longer make code, in list items too (A10, A11, A13, A16, A7), a reference is shown as written, also across content that writes nothing and into or out of a field (A14, A15, A17), the fix is in the shared writer so body, Python, WASM, stories and part names change together (Consumer map, A2, A4, A11, A15), predecessor RED and fixed GREEN (above), independent review and its own labelled commit (checklist), and the harness delta is declared (Hash harness).

## Test matrix

| Case | Modes or state combined | Expected difference or agreement | Wrong implementation rejected |
|---|---|---|---|
| C1 | CR, CRLF, CR at the start, CR before `===`, CR in a heading and a cell | Escaped after every ending | K1, splitting on LF only |
| C2 | Delimiter rows after a hard break, CR, CRLF and LF, and a delimiter-shaped cell | Escaped | K2, no delimiter rule |
| C3 | Four-space and tab-indented delimiter rows | Escaped at the true first character | K3, measuring from the three-space offset |
| C4 | Pipe-less `:-:` | Unchanged | K4, no pipe requirement |
| C5 | Cell with CR and LF | Row stays one line | K5, cells without `one_line` |
| C6 | Heading with CR | Heading stays one line | K6, the `:369` heading site without `one_line` |
| C7 | Ordinary pipes | Unchanged | K7, escaping every pipe in `push_escaped` |
| C8 | Body against story on the same texts | Same escaping | A fix in only one of `escape_markdown_text` and the paragraph writer fails the other test |
| C9 | Indentation after a blank line | Reference written | K8, the rule only on a text's first line |
| C10 | Indentation on a paragraph's first line and after a page break | Reference written | K9, the rule only after a blank line |
| C11 | Tab-led lines | A tab counts to the next multiple of four | K10, tabs not counted |
| C12 | Tab-led heading | Heading first line untouched | K11, every first line treated as opening a block |
| C13 | Whitespace then a hyperlink, at a paragraph's start, after two breaks, two CRs and a page break | Reference written for the line's first whitespace character | K12, `escape_open_indent` not called, the "has other content" condition restored for the last line |
| C14 | Quoted heading with a CR and with a break | One quoted heading line | K13, the quoted-heading branch without `one_line` |
| C15 | Reference in a link destination | `\&` | K14, no `&` arm in `push_link_destination` |
| C16 | Ordinary `&` | Unchanged | K15, every `&` escaped |
| C17 | Reference split across runs | `\&` | K16, no lookahead into following runs |
| C18 | Page break in a heading | A space | K17, `one_line` without the page break |
| C19 | List item page break, list item whitespace before a hyperlink after a blank line | Reference written | K18, revision 3's gating on `opens` for later segments and in `escape_open_indent` |
| C20 | `&l` and `t;` around content that writes nothing | `\&` | K19, `" "` for items that write nothing |
| C21 | `&` at the end of a field result before text `lt;` | `\&` | K20, a field segment judged alone |

Observed RED legs in the body test on the revision 4 prototype (`F330/r4/logs/K1-body.log` to `K20-cli.log`):

| Mutant | Body test RED legs | CLI test |
|---|---|---|
| K1 | `CR`, `LEAD`, `SETEXT`, `CRTABLE`, `CRCR`, `CRCRTAB`, `LEADCODE`, the heading and quoted heading with a CR, the table | RED |
| K2 | the nine table legs and the table | RED |
| K3 | `INDENT`, `TAB` | GREEN |
| K4 | `NOPIPE` | GREEN |
| K5 | the table | GREEN |
| K6 | the `:369` headings, `Title&#13;- item` and `a`, page break, `b` | GREEN |
| K7 | the nine table legs, `ORDINARY`, `LEADPIPE`, `NOTE`, the table | RED |
| K8 | `TWOBREAKS`, `CRCR`, `LFLF`, `CRCRTAB`, `LEADCODE` | RED |
| K9 | `TABPARA`, `SPACEPARA`, `PAGEBREAK`, `TABREF`, the list items | GREEN |
| K10 | `TABPARA`, `CRCRTAB`, `PAGEBREAK`, `LINKTAB`, `TABREF` | GREEN |
| K11 | the tab-led heading | GREEN |
| K12 | `LINKTAB`, `LINKSPACE`, `LINKBREAKS`, `LINKCRCR`, `LINKPAGE`, the list items | GREEN |
| K13 | both quoted headings | GREEN |
| K14 | `LINKREF` | GREEN |
| K15 | `AMP` | GREEN |
| K16 | `SPLITREF`, `EMPTYFIELD`, `COMMENTREF`, `SYMRUNS`, `FIELDAFTER`, `FIELDBEFORE` | GREEN |
| K17 | the heading with a page break | GREEN |
| K18 | the list items only | GREEN |
| K19 | `COMMENTREF`, `SYMRUNS`, `SYMRUN` | GREEN |
| K20 | `FIELDBEFORE` only | GREEN |

Mutant diffs `F330/r4/proto/K1.diff` to `K20.diff`, against the rustfmt-clean prototype, with sha256 values in `F330/r4/logs/artifact-sha256.txt`. The option (a) comparison from revision 3 stays `F330/r3/proto/optA.diff`.

Omitted axes: chart titles already strip CR and pass `opens` true, covered by construction as `escape_markdown_text` is. Real tables and chart tables do not pass through the changed functions. Code spans keep their raw text, and the existing `fx217` and `fx203` controls hold. A list item's first line follows its marker, a continuation line after a blank line is covered by the after-blank rule, and a later segment or whitespace before a hyperlink after a blank line by `opens_block` (A16). Python and WASM call `Document::to_markdown` with no further processing, so the body test covers them without a binding test, and the full Python suite runs at the final gate. A hyperlink's text, a drawing's image or a code span next to an `&` can make the lookahead escape an `&` that the written output does not need, `\&[lt;](...)` for example, which renders the same `&`.

## Rejected alternatives

- Escape every pipe (K7, the PowerPoint rule). It changes every ordinary pipe, including 17 in one sample.
- Escape a leading `|` and `:` on every line. It changes ordinary lines such as `| not a table` and `:) smile`.
- Strip CR, as the chart title writer does, or write it as `&#13;` (Q-F330-2). The first loses a character, the second special-cases CR while LF still needs this story's escaping.
- Strip leading indentation, or write it as no-break spaces. Either changes the document's characters, where a reference keeps them.
- Apply the indentation rule to every first line (K11). It changes heading, list item and cell output, where indentation cannot make code.
- Option (a) for whitespace before a hyperlink. It moves a second existing expectation and every whitespace-only paragraph, as above.
- Escape every `&` (K15), or write `&amp;`. The first moves all 12 sample lines with a plain `&`. `&amp;` is equally correct under CommonMark, but `\&` matches the writer's backslash convention for ASCII punctuation.
- Escape references on the rendered segment instead of per character. It would also touch code spans and the writer's own `&#32;` and `&#9;`.
- Fix the story helper only. Body, Python and WASM keep the defect, which the backlog forbids.

## Test plan

| Timing | Category | Test | Asserts |
|---|---|---|---|
| local scoped | regression | New `markdown_line_endings_and_delimiter_rows_keep_document_text` in `crates/rdocx/tests/regression_test.rs`, a top-level `#[test]` directly after `fx203_markdown_nonempty_table_ends_the_previous_list` (`:403781-403790`). rustfmt-clean text `F330/r4/proto/f330r4-body-test.diff` (sha256 4ef362f2) | A1, A3, A5, A6, A7, A10, A13, A14, A15, A16, A17 |
| local scoped | regression | New `markdown_story_line_endings_and_delimiter_rows_keep_document_text` in `crates/rdocx-cli/tests/integration.rs`, directly after F-X324's `markdown_conversion_escapes_story_text_and_part_names_as_the_body_does` (`crates/rdocx-cli/tests/integration.rs:812`). rustfmt-clean text `F330/r4/proto/f330r4-cli-test.diff` (sha256 fafabad6), against canonical | A2, A4, A6, A11, A15 |
| local scoped | regression | Move the A9 expectation | A9 |
| local scoped | regression | Predecessor: the claim Base with only the two new tests, own `CARGO_TARGET_DIR`, `cargo test --locked --offline -p rdocx --test regression_test -- markdown_line_endings fx203_markdown` and `cargo test --locked --offline -p rdocx-cli --test integration` | RED in both new tests only |
| local scoped | regression | Fixed source, same commands, and `cargo test --no-fail-fast -p rdocx-html` | GREEN, 5, 129, then 15, 8 and 1 passed on the prototype |
| local scoped | regression | Mutants K1 to K20 with sha256 and verified restore, each against both new tests | All twenty RED in the body test, K1, K2, K7 and K8 also in the CLI test, as the Test matrix records |
| local scoped | regression | Controls on the fixed source: `cargo test -p rdocx --lib -- markdown fx217 roundtrip fx281_chart fx309_check_original_selection`, `cargo test -p rdocx --test regression_test -- accepted_ every_exporter_writes_what_the_text_readers_read fx203_markdown unrendered_number_formats_survive_without_decimal_coercion markdown_line_endings`, `cargo test -p rdocx --test integration_test -- fx308_feature_consumers_have_exact_surface`, the whole CLI integration binary | 26, 42, 1 and 129 passed (`F330/r4/logs/fix-lib-exporters.log`, `fix-regression-exporters.log`, `fix-integration-exporters.log`, `fix-cli.log`) |
| local scoped | risk rider | `cargo fmt --all --check`, `cargo clippy -p rdocx-html --all-targets -- -D warnings`, `python3 scripts/prose_check.py` | Pass. Clippy passes on the prototype (`F330/r4/logs/fix-clippy.log`), the prototype is rustfmt-clean, and both test diffs are rustfmt-clean in custody |
| final sprint | risk rider | `/verify --full` with the hash harness and the Python suite | Pass, harness unchanged |

Test gate: regression.

## HLD impact

- `docs/hld/10-bindings-spec.md`, "Word chart text export", after the paragraph defining `to_markdown_with_diagnostics` (lines 5243-5247), add: "Word Markdown, used by `to_markdown`, its Python and WASM bindings and CLI conversion, targets CommonMark with GFM tables and strikethrough, and writes document text so that a reader shows it as written. It treats a carriage return, a carriage return and line feed, and a line feed as line endings and escapes a block marker after each of them. It escapes the first character of a line made only of pipes, hyphens, colons and whitespace with at least one pipe and one hyphen, so no table forms. A line that opens a block with four columns of leading whitespace has its first whitespace character written as a character reference, so it cannot become code. An `&` that would start an entity or numeric character reference is escaped, in text and in link destinations, but not in code spans. Headings and table cells write every line ending as `<br>` and a page break as a space. Dollar math, bare autolinks, definition lists and superscript are outside the target dialect."
- `docs/hld/10-bindings-spec.md`, "CLIs", after the `convert` sentence F-X324 adds at line 4674, add: "Story text and part names take the same Markdown escaping as body text, as \"Word chart text export\" describes."
- `docs/hld/14-development-backlog.md`, `### F-X330`, lines 9550-9558: at approval the INT retitles the heading to "F-X330, Keep document text literal in Markdown conversion", with `docs/sprints/BACKLOG.md:912` and `docs/sprints/CURRENT_SPRINT.md:70`, and adds one sentence after "Escape both in the shared writer, so body text and, through the F-X324 helper, story text are fixed together.": "Widened on 2026-11-13 by design contract passes 1 and 2: under Q-F330-3, a line that opens a block, the start of a paragraph, a line after a blank one or whitespace before a hyperlink, with four columns of leading whitespace is an indented code block, so its first whitespace character is written as `&#32;` or `&#9;`, and under Q-F330-4, an entity or numeric character reference in document text, part names and link destinations included, is written with its `&` escaped, so it shows as written."

## Risk routing

- **Shared semantic behavior with multiple consumers**: body, Python, WASM, CLI stories and part names compared on the same texts through one writer (C8).
- **Public API of a published crate**: no signature changes. `rdocx-html` output changes as Semver states, and the sprint union's `cargo publish --dry-run` already runs.
- **Grammar, scope, compatibility mode**: GFM table grammar, CommonMark line endings, indented code, tab stops and references, in the stated target dialect. The pinned parser is pulldown-cmark 0.13.6. pandoc 3.11 is unpinned design evidence only.
- Not triggered: no OOXML parser or serializer, unit, layout, crate edge, trait, generic, module, file, flag or binding change.

## Hash harness

Unchanged. The harness hashes DOCX parts, PNG and PDF (`scripts/hash_harness.py:30-48`), none of which the Markdown writer produces. On the revision 4 prototype `python3 scripts/hash_harness.py --check` reported 49 entries matching (`F330/r4/logs/fix-hash-harness.log`). `generate_all_samples` also writes a `.md` per sample (`crates/rdocx/examples/generate_all_samples.rs:88-91`), and all seven are byte-identical between the predecessor and the revision 4 fix (`F330/r4/out/samples-pred/`, `F330/r4/out/samples-fix/`, `F330/r4/logs/run.log`). They hold 12 lines with a plain `&` (5 in `feature_showcase`, 3 in `quote`, 2 in `invoice`, 1 each in `proposal` and `report`), none of which starts a reference, and those lines are unchanged. The samples also hold 20 ordinary body pipes, no CR, no delimiter-shaped line and no paragraph that starts with a tab or four spaces.

## Implementation checklist

- [x] Re-pin the claim Base by content as Dependency readiness states. F-X324 is done
- [x] Predecessor RED with only the two new tests added, own target
- [x] Product as `F330/r4/proto/f330r4-fix.diff`
- [x] Move the A9 expectation
- [x] GREEN, then K1 to K20 with sha256 and verified restore
- [x] Controls, fmt, clippy, prose check
- [x] Both HLD 10 sentences, and confirm the INT applied the HLD 14 retitle and sentence
- [x] Independent `/microscope` review
- [x] Labelled behaviour commit `F-X330, keep document text literal in Markdown conversion`, with `Tests,` and `Harness, unchanged` trailer lines and a body line naming the changed Markdown cases and the one moved expectation
- [ ] Final sprint: `/verify --full` with the hash harness and the Python suite

## Contract closure

Every promised operation has an entry point and an A-ID: line endings (A1, A2), delimiter rows (A3, A4), one-line headings, quoted headings and cells (A5, A7), unchanged ordinary text (A6, A12), existing controls (A8), the one moved expectation (A9), indented code in text, before hyperlinks and in list items (A10, A11, A13, A16) and references in text, around content that writes nothing, through fields, in link destinations and in part names (A14, A15, A17). The target dialect, the delimiter-row grammar, the line-ending set, the opening-line rule and the reference trigger are each stated once, in Behavior contracts, and the callers' `opens` choices once, in Where text opens a block. No public signature, cached projection, numeric conversion, XML placement or performance budget is involved. The plan stays a draft until an independent contract pass finds it closed and the INT approves it.

## Open questions

| ID | Affected F-IDs and A-IDs | Decision and recommendation | Status and answer/source |
|---|---|---|---|
| Q-F330-1 | F-X330 A5, K5, K6, K13 | Raw line endings in headings and table cells written as `<br>` through `one_line` | Answered: accepted by the INT on 2026-11-13, adopting design contract pass 1 |
| Q-F330-2 | F-X330 A1, A2 | Keep a lone CR as a line ending and escape the next line, or write it as `&#13;` | Answered: keep it as a line ending, by the INT on 2026-11-13, adopting design contract pass 1 |
| Q-F330-3 | F-X330 A9 to A11, A13, A16, K8 to K12, K18, HLD 14 | Indented code from a line that opens a block, including whitespace before a hyperlink | Answered: in scope, by the INT on 2026-11-13, adopting design contract passes 1 and 2. The backlog sentence in HLD impact is applied by the INT at approval |
| Q-F330-4 | F-X330 A14, A15, A17, K14 to K16, K19, K20, HLD 14, title | Entity and numeric character references in document text | Answered: folded into F-X330 with the retitle, by the INT on 2026-11-13, adopting design contract pass 2, S2. Escape `&` as `\&` only where it starts a reference, in the `push_escaped` paths with text-level lookahead and in `push_link_destination`, not in code spans |

## INT approval, 2026-11-13

The claude INT approves revision 4 (sha256 584fd046) after design contract passes 1 to 4, the last with 0 defects, 0 smells and 2 nitpicks (`.claude/reviews/F-X330-design-contract-pass-4.md`). At approval the INT applied the retitle to all carriers, including the run state, and the backlog sentence for Q-F330-3 and Q-F330-4. The pass 4 nitpicks are for the implementer: re-pin the body test anchor by function name after F-X327's regression test landed, and record a final clean format log in custody.

## INT clarification, microscope pass 1 scope, 2026-11-13

Recorded by the claude INT from microscope pass 1 (`~/rdocx-temp-custody-20261112/s961-f330-impl-1/reviews/F-X330-microscope-pass-1.md`). The story promises that document text is shown as written, so these shapes found by the review are in scope, though they predate it. A block marker after any leading spaces and tabs on a line that does not open a block, and on the first line of a list item or heading, is escaped, so a tab or deep indent before `#`, `-`, `+`, `>` or a setext underline can no longer start a block inside a list item, a quote or a heading, including after a lone CR. A heading whose text ends in ` #` keeps it. A list item that starts with a page break no longer reads as a thematic break. Chart table cells write a lone CR as `<br>`, matching body cells. The CRLF heading and cell case writes one `<br>`. The two quadratic paths, the per-segment line-ending search in `escape_open_indent` and the per-`&` copy of the remaining text, are made linear with byte-identical output. Test legs are added for `&#X41;`, `&frac12;`, `&#0000060;`, `&#x00003C;`, a 31-letter entity name split across runs, a CRLF in a heading and a cell, and each new shape, so the reviewer's surviving mutants M1 to M4, M6 and M10 are RED. The HLD 10 sentence names the first non-whitespace character and matches what the writer does. `AT&T;` gaining an escape is accepted, since it renders the same.

## INT clarification 2, microscope pass 2 scope, 2026-11-13

Recorded by the claude INT from microscope pass 2 (`~/rdocx-temp-custody-20261112/s961-f330-impl-1/reviews/F-X330-microscope-pass-2.md`). A line ending inside an inline code span is written as one space. CommonMark already renders such a line ending as a space, so the rendered text is unchanged, and the wider line-start escape can no longer put a visible backslash inside a code span. The same rule removes the column-zero case and the literal `<br>` inside a code span in a heading or a table cell. Field result gathering across two or more result runs gets its own regression legs. The HLD impact item for the "CLIs" sentence is struck: the sentence F-X324 already added there says the same thing, so pass 2 removed the duplicate and completion records the item as met by it. A `Quote` paragraph's leading tab written as `&#9;` is accepted.

Checklist note, 2026-11-13, claude INT at integration: the items are implemented and evidenced in `~/rdocx-temp-custody-20261112/s961-f330-impl-1`, and the worker ticked them in its behaviour commit `c9297836`. The scope grew twice by INT ruling, at microscope pass 1 to the indented marker, trailing heading `#`, page break item and chart cell shapes with linear escaping, and at pass 2 to code span line endings written as one space and multi-run field legs. The HLD 10 "CLIs" item is met by the sentence F-X324 already added, so only the Word Markdown paragraph changes. Predecessor RED and fixed GREEN hold on the body, CLI and chart tests, mutants K1 to K40 are all RED, the 7 samples are byte-identical and the worker hash harness matched 49 entries. Independent microscope passes 1 to 3 ended at 0 defects and 0 smells, and the pass 3 nitpick is closed by the `CODEPAD` leg and K40. A `Quote` paragraph's leading tab written as `&#9;` is accepted, and emphasis next to punctuation moves to F-X335. Only the final sprint `/verify --full` stays pending.

## Local provider checkpoint, 2026-11-13

The claude INT records the scoped local gate as passed at integration, as the provider for F-X335, which edits the same Markdown writer. It actually passed predecessor RED and fixed GREEN on the body, CLI and chart tests, mutants K1 to K40, the lib, regression, integration and CLI controls, strict lint, format and prose, the 7 samples byte-identical, a worker hash harness with 49 entries matching, and independent microscope passes 1 to 3 ending at 0 defects and 0 smells. The source is integrated at `3f921ab4`, the squash of the reviewed worker head `c9297836`. The final sprint `/verify --full` with the hash harness and the Python suite stays pending. No AS_BUILT or SPRINT_TRACKER entry is written here.
