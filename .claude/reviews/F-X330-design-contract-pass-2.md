# F-X330, design contract, pass 2

**Reviewed**: `F-X330-design.md` draft revision 2 (sha256 6701611bb26d398b5105d7566350eba03ef189b7f6d952d13bdad0535f76161c, 271 lines), diffed against revision 1 (`f330/r2/F-X330-design.rev1.md`, sha256 d99f9fa6, equal to the pass 1 subject). Also reviewed: the prototype `f330/r2/proto/f330r2-fix.diff`, which gives `markdown.rs` b79f63db, the moved `rdocx-html` expectation, the revision 2 tests, mutants K8 to K11 and the logs under `f330/r2/logs/`. Every hash in `f330/r2/logs/artifact-sha256.txt` verified. Source read at canonical `sprint/s96.1` c0c6197d. This pass also rules on the coordinator's added questions, entity references and dialect scope.
**Reviewer**: independent design contract reviewer, not the drafter
**Verdict**: 1 defect, 2 smells, 2 nitpicks

## Pin check

Revision 2 pins 477c34d3. Between there and c0c6197d the only source change is `crates/rpptx/tests/integration.rs`. At c0c6197d, `crates/rdocx-html/src/markdown.rs` is 34104fe2, the base the F-X324 prototype `markdown.f324.rs` (e9cfebf4) extends. Every cited `rdocx-html` line still holds.

## Independent evidence

I used a `git archive` export of c0c6197d at `/private/tmp/s961-f330-cp2-export`, with its own target `/private/tmp/s961-f330-cp2-target`. The setup was toolchain 1.97.1, `--locked --offline --jobs 2`, `RUST_MIN_STACK=8388608`, and the oracle bin first on PATH. I switched between two states:

- **Predecessor**: `f330/proto/markdown.f324.rs` with `r2/proto/lib.f324.rs`.
- **Fix**: `r2/proto/markdown.f330r2.rs` with `r2/proto/lib.f330r2.rs`.

Each case is one paragraph, heading, quoted paragraph or table cell, written through `Document::to_markdown`. It is read with the pinned pulldown-cmark 0.13.6 under the importer's options `ENABLE_TABLES | ENABLE_STRIKETHROUGH` (`crates/rdocx/src/html.rs:588`), and also with `Options::all()` for the dialect questions.

| Case | Predecessor reads | Fix writes, reads |
|---|---|---|
| `<w:t>    </w:t>` then a hyperlink | CODE | `    [link](https://example.com/)`, CODE |
| `<w:tab/>` then a hyperlink | CODE | `\t[link](...)`, CODE |
| `a`, two `<w:br/>`, `<w:t>    </w:t>`, hyperlink | p, CODE | p, CODE |
| `a&#13;&#13;    ` then a hyperlink | p, CODE | p, CODE |
| `a`, page break, `<w:t>    </w:t>`, hyperlink | p, hr, CODE | p, hr, CODE |
| hyperlink then `&#10;&#10;    code` | p, CODE | `&#32;   code`, p, p |
| link text `a&#13;&#13;    code` | p, CODE | `&#32;`, p, p |
| `   ` then `<w:tab/>code` (3 + tab) | CODE | `&#32;  \tcode`, p |
| ` `, tab, `  code` | CODE | `&#32;\t  code`, p |
| `a&#13;&#13;   ` then tab, `code` | p, CODE | p, p |
| four U+00A0 then `code`, also after `&#13;&#13;` | p | unchanged, p (not CommonMark whitespace) |
| `a`, page break, tab, `code` | p, hr, CODE | `&#9;code`, p, hr, p |
| `a&#13;\t&#13;    code` (tab-only line) | p, CODE | p, p |
| field result `x`, two breaks, `    code` | p, CODE | p, p |
| Heading `a`, page break, tab, `b` | H1, hr, CODE | `# a<br><br>---<br><br>&#9;b`, H1 |
| Heading `a&#13;&#13;    b` | H1, CODE | one H1 |
| Cell `a&#13;&#13;    code` | p, CODE, p (table lost) | one table row |
| Cells `a<br><br>    code`, `a`, `<w:br/>`, tab, `b` | table | table, one row |
| Quote style, tab-led | | `> &#9;quoted`, quote with p |
| Quote style, `a&#10;&#10;    code` | | `> a\n> \n> &#32;   code`, quote with p, p |
| Quote style with `w:outlineLvl` 0, `Title&#13;- item` | | `> # Title\r\- item`, quote with H1, then p outside |
| Quote style with `w:outlineLvl` 0, `Title`, `<w:br/>`, `more` | | `> # Title  \n> more`, quote with H1 and p |

The drafter's logs agree with what I observed. The body test is RED on the predecessor (4 passed, 1 failed) and GREEN on the fix (5 passed). The CLI suite has 129 passed, and `rdocx-html` with the moved expectation has 15, 8 and 1 passed. K8 to K11 are each RED in the body test. I did not rerun the mutants.

## Defects

### D1 (retained from pass 1), whitespace written before a hyperlink still makes an indented code block
`F-X330-design.md:69`, `F-X330-design.md:75-76`, `f330/r2/proto/markdown.f330r2.rs` (`escape_line_start` and `push_inline_segment`)

The fix decides indentation separately in each inline segment. A link change starts a new segment.

- When a paragraph's leading tab or spaces sit in the plain segment before a hyperlink, that segment's line is whitespace only. `escape_line_start` skips it on the "has other content" condition.
- The link segment never opens a block, because `opens` is forced false for link text.
- The written line `\t[link](...)` or `    [link](...)` therefore still opens a block with four columns, and pulldown-cmark reads it as code.

Five observed shapes still fail on the fix: a tab and then a hyperlink, four spaces and then a hyperlink, and the same after two `<w:br/>`, after `&#13;&#13;` and after a page break. A paragraph that begins with a tab and then a hyperlink is ordinary Word input, such as an indented reference line. This is the D1 class, unclosed.

Repair, either way works:
- (a) When a segment's last line is unterminated, opens a block and its whitespace reaches four columns, write the reference even though the line has no other content in this segment.
- (b) Carry the open line's column count into the next segment, and let a link segment write the reference before its `[` when the line it continues opened a block.

Option (a) is the smaller change. It may also write `&#32;` on a paragraph's trailing whitespace-only line, which renders the same, and a control should pin that. Add the five shapes as body-test legs, and add a mutant that restores the "has other content" condition for the last line.

## Smells

### S1, a third heading site is not routed through `one_line`
`F-X330-design.md:68`, `F-X330-design.md:155`, `F-X330-design.md:172`, `crates/rdocx-html/src/markdown.rs:289`

Rule 3 and the Behavior contracts row promise that "every hard break and raw line ending is `<br>`" in a heading, at "the two heading sites (`markdown.rs:318`, `:369`)". A heading also reaches the quoted branch. That happens when a `Quote` paragraph has `w:outlineLvl`, or when a heading sits in an imported container. There `markdown.rs:289` writes `"#".repeat(..)` plus `text.trim()`, with no `<br>` conversion, before the quote prefix is added per LF line.

On the fix, `Title&#13;- item` gives `> # Title\r\- item`, which reads as a quoted H1 and then a paragraph outside the quote. `Title`, `<w:br/>`, `more` gives `> # Title  \n> more`, which reads as H1 plus a paragraph. The LINE_BREAK form predates this story, but the plan's one-line-heading contract claims coverage of heading sites, and this publisher is missing.

Repair: use `one_line(text.trim())` at `:289` too. Add a quoted-heading leg with a CR and one with a `<w:br/>`.

### S2, entity and character references in document text are decoded on render, and F-X330 should own the repair
`crates/rdocx-html/src/markdown.rs:686-691` (`push_escaped`), `crates/rdocx-html/src/markdown.rs:656` (`push_link_destination`), `docs/hld/14-development-backlog.md:9550-9557`

Observed on both the predecessor and the fix:
- Body text `a &#60;b&#62; c`, as XML `&amp;#60;`, is written raw and rendered as `a <b> c`.
- `&lt;y&gt;` renders as `<y>`.
- `&#x3C;tag&#x3E;` renders as `<tag>`.
- `&copy;` renders as `©`.
- `AT&T` and `Terms & Conditions` are unaffected, because a CommonMark reference needs a closing `;`.

The decoded `<` is emitted as text, so nothing is injected. The F-X324 microscope's part name `/word/h&#60;b&#62;.xml` is the same defect through `escape_markdown_text`.

Ruling: it belongs in F-X330, with a new Q-F330-4, a backlog sentence and a retitle.
- It is the same writer and the same consumers (body, Python, WASM, CLI stories, part names, cells, alt text and chart text, all of which go through `push_escaped`), and the same class: document text not shown as written.
- It interacts with F-X330's own `&#32;` and `&#9;`. The `&` escape must run on document text before `escape_line_start` inserts those references, so one story has to own and test the ordering. `push_escaped` already runs per character before `escape_block_starts`, so the order falls out naturally, but it needs a leg.

The escape:
- Escape `&` only where CommonMark would start a reference. That means `&#` followed by 1 to 7 digits and `;`, `&#x` or `&#X` followed by 1 to 6 hex digits and `;`, or `&` followed by an ASCII letter, then letters or digits, and `;`.
- The last pattern is a superset of the HTML5 entity names. An extra escape on a non-name such as `&foo;` renders identically, so no name table is needed.
- Write it as `\&`, the writer's existing backslash convention for ASCII punctuation. `&amp;` is equally correct under CommonMark, and the INT may prefer it. The trigger is what matters, not the spelling.
- Every other `&` stays raw. The seven sample `.md` files hold 12 lines with a plain `&`, such as `Shading & Borders` and `$195.00`, and none forms a reference, so samples stay byte-identical. Escaping every `&` would move all 12.
- `push_escaped` has no lookahead, so the check must run on the text, not per character.
- Apply it wherever CommonMark decodes references: text, alt text and link text through `push_escaped`, and link destinations in `push_link_destination`. Code spans are not decoded, and the `HTMLCode` path rightly writes them raw.

Legs to add:
- Body `&#60;b&#62;`, `&lt;y&gt;`, `&#x3C;` and `&copy;` read back literally.
- `AT&T` and `a & b` unchanged.
- A tab-led paragraph whose text continues with a literal `&#9;x`, expected `&#9;\&#9;x`.
- A story part name with `&#60;`.
- A hyperlink URL containing `&lt;`.

Mutants: the escape skipped in link destinations, and an unconditional escape that moves the ordinary legs.

When folding this in, retitle F-X330 in every carrier. The registered title, "Escape carriage returns and table delimiter rows in Markdown conversion", already understates the indentation scope and would omit references. "Keep document text literal in Markdown conversion" fits, as the F-X327 retitle precedent shows.

## Nitpicks

- `F-X330-design.md:68`, a page break inside a heading is now written as `<br><br>---<br><br>`, so the heading shows a literal `---`. That is better than the predecessor, which split the heading into H1, hr and code. The cell writer replaces a page break with a space, and headings could do the same.
- `F-X330-design.md:150-156`, the plan never names its target dialect, so dialect questions keep returning. State it once in Behavior contracts and in the HLD 10 sentence: CommonMark plus GFM tables and strikethrough, as the importer reads it with pinned pulldown-cmark 0.13.6 (`crates/rdocx/src/html.rs:588`), and as `docs/hld/12-testing-strategy.md:5511-5513` validates with cmark-gfm limited to tables and strikethrough. The writer's own header says "GFM-compatible" (`markdown.rs:1`).

## Rulings on the INT's questions

### 1. Is D1 closed?

No, see D1 above. Every other shape I tried is closed. That covers a tab or spaces opening a paragraph, a line after a blank line made by breaks, CRs, LFs or a tab-only line, text after a page break, 3 spaces plus a tab, 1 space, a tab and 2 spaces, a field result with two breaks, link text after a blank line, and plain text after a link. In blockquotes, the first line and a line after an LF blank line keep the quote with a paragraph. After a CR blank line the quote ends, because the writer prefixes LF lines only, and the line reads as a paragraph outside it. That is the accepted two-line-ending split, not code. Leading U+00A0 is correctly left alone, because it is not CommonMark whitespace and never makes code.

### 2. Is `opens=false` right for headings, items and cells?

Yes.
- **Headings**: the first line is trimmed (`markdown.rs:318`, `:369`, and `:289` once S1 is fixed).
- **List items**: the first line is trimmed with `trim_matches` on ASCII whitespace before the marker is written. Later item lines still get the rule after a blank line, because `escape_block_starts` recomputes `opens` per line.
- **Cells**: a cell is one line after `one_line`, so text after `<br>` is inline and cannot open a block. I confirmed this: `a<br><br>&#32;   code` and `a<br>\tb` both stay one row. The `&#32;` that the after-blank rule writes inside a cell renders as a space, so it is harmless.

K11 shows that treating every first line as opening would wrongly touch a heading.

### 3. Is moving A9's expectation a fix?

Yes. Under pinned pulldown-cmark 0.13.6, the old expected string ` \t  **bold**` (1 space plus a tab is 4 columns) reads as `<pre><code>  **bold**`, so the old expectation pinned a code block. The new `&#32;\t  **bold**` reads as `<p> \t  <strong>bold</strong></p>`. The literal whitespace the test name promises is kept, because the reference decodes to the same space. The predecessor run shows it as the only existing expectation that moves.

### 4. The proposed backlog sentence

It is accurate for what it covers (`F-X330-design.md:236`). Apply it with two changes:
- Add the hyperlink case once D1 is repaired, or keep the wording general, which it already is.
- Extend it for S2, for example: "Widened again under Q-F330-4: an entity or numeric character reference in document text is written with its `&` escaped, so it shows as written."

Apply the retitle in S2 in the same change.

## Dialect scope

rdocx targets CommonMark plus GFM tables and strikethrough. The importer enables exactly those two options, HLD 12 validates with cmark-gfm limited to them, and the writer emits only those extensions. On that basis:

- **pandoc gfm math, `$x$`**: out of scope. Dollar math is not part of the target dialect. pulldown-cmark reads it as text under the importer's options, and only `Options::all()` produces a math span. Escaping `$` would also change every price in the samples.
- **Bare URL and email autolinks**: out of scope. These come from the GFM autolink extension, which the target does not enable, and pulldown-cmark 0.13.6 renders them as plain text even under `Options::all()`. Where a renderer does autolink them, the text is unchanged and only becomes clickable.
- **pulldown-cmark definition lists and superscript**: out of scope. They are optional extensions outside the importer's options. Under `Options::all()`, `term` followed by `: definition` becomes a `<dl>` and `^sup^` becomes `<sup>`, while under the importer's options both are text.

Record these exclusions once in the plan, as the second nitpick asks, so the dialect boundary is part of the contract.

## Not found

- **correctness**: CRLF, CR and LF handling, delimiter rows and the cell composition are as pass 1 found them. The `opens_block` suffix logic is correct for page-break segments, and for segments after a link or a hard break. No panics are introduced, and slicing stays on ASCII boundaries.
- **contract**: the private `opens` parameter adds no public surface, and `escape_markdown_text` keeps its signature.
- **hash harness**: the harness hashes no Markdown, and the samples are rechecked as unchanged.

## Cleanup

The export and target were removed with `rm -r` after the runs.

Verdict: revise
