# F-X330, design contract, pass 3

**Reviewed**: `F-X330-design.md` draft revision 3 (sha256 0ce21396692f3439984bf876e05958bf017c3424ddf78972fba9c35c78d39c3e, 292 lines), diffed against revision 2 (`f330/r3/F-X330-design.rev2.md`, sha256 6701611b, equal to the pass 2 subject). Also reviewed:
- the prototype `f330/r3/proto/f330r3-fix.diff`, which gives `markdown.rs` 3a5f171c
- the option (a) comparison
- the test diffs `f330r3-body-test.diff` (2989f9a9) and `f330r3-cli-test.diff` (4804e9da)
- mutants K12 to K17, and the logs under `f330/r3/logs/`

Every hash in `f330/r3/logs/artifact-sha256.txt` verified. Source read at canonical `sprint/s96.1` 68ccbe50, which carries F-X324 integrated at 1b57631f (checkpoint 3db45a63).
**Reviewer**: independent design contract reviewer, not the drafter
**Verdict**: 1 defect, 1 smell, 1 nitpick

## Pin check

Revision 3 pins c0c6197d with the F-X324 prototype layered on. At 68ccbe50, the F-X324 integrated tree is byte-identical to that layered predecessor:
- `crates/rdocx-html/src/markdown.rs` is e9cfebf4, equal to `f330/proto/markdown.f324.rs`.
- `crates/rdocx-html/src/lib.rs` is 6ddcab07, equal to `r2/proto/lib.f324.rs`.
- `crates/rdocx/tests/regression_test.rs` is e0a7a363, equal to `r3/proto/regression_test.base.rs`.

Both custody test diffs apply cleanly to the canonical test files, and `cargo fmt --all --check` passes with them applied and the fixed `markdown.rs`. So every revision 3 run stands as evidence against the real predecessor. `r3/proto/regression_test.f330r3.rs` and `integration.f330r3.rs` are stale run copies that rustfmt rejects, and they are not the artifacts the Test plan names.

## Independent evidence

I used a `git archive` export of 68ccbe50 at `/private/tmp/s961-f330-cp3-export`, with its own target `/private/tmp/s961-f330-cp3-target`. The setup was toolchain 1.97.1, `--locked --offline --jobs 2`, `RUST_MIN_STACK=8388608`, and the oracle bin first on PATH. The probe compiled the same cases against three versions of `markdown.rs`:

- **Predecessor**: canonical.
- **Revision 2**: `r2/proto/markdown.f330r2.rs`.
- **Revision 3**: `r3/proto/markdown.f330r3.rs`.

Each case is one paragraph or bullet list item, written through `Document::to_markdown` and read with the pinned pulldown-cmark 0.13.6 under the importer's options. Document text holding `&` was XML-escaped, so the Markdown writer saw the literal characters.

| Case | Predecessor | Revision 2 | Revision 3 |
|---|---|---|---|
| tab, empty field, hyperlink | CODE | CODE | `&#9;[link](...)`, p |
| tab, field with `  `, hyperlink | CODE | CODE | p |
| `  `, field with `  `, hyperlink | CODE | CODE | p |
| tab, field `x`, hyperlink | CODE | CODE | p |
| `  `, ` `, ` ` in three runs, hyperlink | CODE | CODE | `&#32;   [link]`, p |
| `    `, empty hyperlink, `x` | CODE | | `&#32;   x`, p |
| `a`, two breaks, tab, empty field, hyperlink | p, CODE | | p, p |
| `a`, page break, `    `, hyperlink | p, hr, CODE | p, hr, CODE | p, hr, p |
| whitespace-only paragraph | nothing | | `    ` unchanged |
| **bullet item `a`, page break, `    code`** | item p, hr, CODE | **item p, hr, p** | **item p, hr, CODE** |
| **bullet item `a`, two breaks, `    `, hyperlink** | item p, CODE | item p, CODE | **item p, CODE** |
| bullet item `a&#10;&#10;    code` | item p, CODE | item p, p | item p, p |
| `&AMP; &LT; &Lt; &COPY; &copy;` | decoded | decoded | `\&` each, literal |
| `&#X3C; &#x3c;` | decoded | | `\&` each, literal |
| `&#00000060;` (8 digits), `&#0000060;` (7) | literal, decoded | | raw and literal, `\&` and literal |
| `&#x000003C;` (7 hex), `&#x00003C;` (6) | literal, decoded | | raw and literal, `\&` and literal |
| `&CounterClockwiseContourIntegral;`, also split as `&`+name and over three runs | `∳` | | `\&`, literal in all three |
| `&l` + `t;` in two runs | decoded | | `\&lt;`, literal |
| `&l`, tab, `t;` | literal | | literal, no escape needed |
| `&` + simple field `lt;`, simple field `&` + `lt;` | decoded | | `\&lt;`, literal |
| **`&` + complex field result `lt;`** | decoded | | **decoded** |
| **complex field result `&` + text `lt;`** | decoded | | **decoded** |
| **`&l` + empty field, comment reference, symbol, or a symbol in the same run + `t;`** | decoded | | **decoded** |
| `&` + hyperlink text `lt;` | | | `\&[lt;](...)`, literal |
| link text `&lt;`, URL `?a=1&lt;b` | decoded, href `%3C` | | `\&lt;` in both, literal |
| `HTMLCode` run `&lt;b&gt;` | literal in code | | unchanged, literal in code |
| `&` + `HTMLCode` run `lt;` | | | `\&`, then the code span, literal |
| `AT&T, a & b, &; &#; &#x;` | literal | | unchanged |

The drafter's logs agree with the fix rows. The body test is RED on the predecessor and GREEN on the fix (5 passed), the CLI suite has 129 passed, and K12 to K17 are each RED in the body test. I did not rerun the mutants.

## Defects

### D1 (retained), in a list item, a page break or whitespace before a hyperlink still makes an indented code block, and revision 3 regressed the page-break case
`F-X330-design.md:74-82`, `F-X330-design.md:222`, `f330/r3/proto/markdown.f330r3.rs:797`, `:574-575`

Revision 3 gates both later-segment paths on the paragraph-level `opens` flag:
- `opens_here = opens && link.is_none() && (out.is_empty() || opens_block(out))` at `:797`.
- `if opens && (start == 0 || opens_block(..))` in `escape_open_indent` at `:574-575`.

`opens` is false for a list item, because the item's first line follows its marker. That flag only describes the first line, though. Inside an item, a line after a blank line opens a block at the item's content column. The writer prefixes it with that column (`markdown.rs:397-408`), so four further columns make code.

Revision 2 computed a later segment's flag from `opens_block(out)` alone, and revision 3 changed that. Observed:
- A bullet item `a`, page break, `    code` gives `- a\n  \n  ---\n  \n      code`, which reads as code inside the item. Revision 2 read it as a paragraph, so this is a regression.
- A bullet item `a`, two `<w:br/>`, `    `, hyperlink gives `      [link](...)` after the blank item line, which reads as code in every revision.

The plan's claim that "a continuation line after a blank line is covered by the after-blank rule" (`:222`) holds only within one segment. The bullet item `a&#10;&#10;    code` is fixed in both revisions.

Repair:
- Let `opens` govern only the paragraph's first line.
- In `push_inline_segment`, use `link.is_none() && if out.is_empty() { opens } else { opens_block(out) }`, as revision 2 did.
- In `escape_open_indent`, use `(start == 0 && opens) || (start > 0 && opens_block(&out[..start]))`.

For headings and cells this is harmless, because `one_line` keeps them on one line and a reference renders the same character. Add the two list-item legs, and a mutant that restores revision 3's `opens &&` gating.

## Smells

### S1, the reference lookahead treats content that writes nothing as a terminator, and treats a complex field as one, so the recorded residual is both understated and unnecessary
`F-X330-design.md:92`, `F-X330-design.md:222`, `f330/r3/proto/markdown.f330r3.rs:905-911` (`reference_text`), the field display arm of `collect_run_pieces`

The plan says "only text content counts, so a tab, break, field or drawing ends it". It records one residual: an `&` directly before a field whose cached result begins with `lt;`. In the output, though, the reference ends only where the writer writes a non-name character. `reference_text` returns `" "` for every non-text content, but:

- **Content that writes nothing.** `Symbol`, `FootnoteRef`, `EndnoteRef`, `CommentReference`, an image-less `Drawing` and a field with an empty result write nothing, so they join the text on either side. Observed on the fix: `&l`, then an empty field, a comment reference or a symbol, then `t;`, gives `&lt;`, decoded to `<`. The same happens with a symbol inside the same run.
- **A complex field writes its cached result.** Observed on the fix: `&` followed by a complex field result `lt;` is decoded. That is the recorded residual. Its mirror, a complex field result `&` followed by text `lt;`, is also decoded, and the plan does not record it. The field display arm judges each display segment only within itself.

A simple field whose runs are ordinary text is already handled.

Ruling: close it, not log it. The user wants writer fidelity defects fixed in this sprint, and the repair stays in the same model.
- `reference_text` should return the text each content item actually writes: run text, a field's cached display text up to its first line or page break, `""` for content that writes nothing, and `" "` for a tab, break, image or other separator.
- The field display arm should judge each segment with the rest of the field's display and the following content as its `following` text.

Add legs for the comment-reference and symbol split, the empty-field split, and both complex-field directions. Add a mutant that restores `" "` for content that writes nothing.

## Nitpicks

- `F-X330-design.md:145-147`, Dependency readiness still says F-X324 is "approved and in progress" and pins c0c6197d. At 68ccbe50, F-X324 is done (`docs/sprints/BACKLOG.md`, checkpoint 3db45a63), and its integrated tree equals this story's predecessor byte for byte. Update the readiness text and re-pin. F-X332, registered since, concerns CI jobs, not `markdown.rs`.

## Rulings on the INT's questions

### 1. Does option (b) close every hyperlink and indent shape?

In plain and quoted paragraphs, yes, including the mixed shapes asked for:
- tab, empty field, link
- tab or spaces with a whitespace-only field before a link
- tab, field `x`, link
- whitespace split over three runs before a link
- whitespace, an empty link, then text
- the same after two breaks or a page break

Option (b) is also the right choice over (a): a whitespace-only line is blank and never code, and (b) leaves whitespace-only paragraphs and the second `fx203` expectation alone.

In list items it does not close the cross-segment shapes. That is D1.

### 2. Is the entity rule correct and complete?

The trigger is correct:
- **Case sensitivity**: names match case-insensitively by construction, because any letter-led name is escaped. `&AMP;`, `&LT;`, `&Lt;` and `&COPY;` are all caught.
- **Uppercase `&#X`**: handled.
- **More than 7 digits**: correctly left raw. pulldown-cmark renders `&#00000060;` literally, as CommonMark requires.
- **7 digits and 6 hex digits**: escaped.
- **More than 6 hex digits**: left raw and literal.
- **Plain `&`, `&;`, `&#;`, `&#x;`**: unchanged.

The 32-character `REFERENCE_REACH` is exact. The longest HTML5 name, `CounterClockwiseContourIntegral`, has 31 letters plus `;`, and the probe catches it whole, split after `&`, and split over three runs. The text within the current run is unbounded, so the bound only limits the next runs, where a longer name cannot be a reference anyway.

A reference split around a non-text element is where the rule is incomplete. That is S1: elements that write nothing join the halves, and complex fields carry text. The field residual is not acceptable as logged, because the stated cause is wrong in part and the fix is small, so it must be closed.

### 3. Is the code-span exclusion right?

Yes. CommonMark recognizes entity and numeric references in every context except code spans and code blocks. The `HTMLCode` path writes raw text in backticks, and `&lt;b&gt;` renders literally inside `<code>`. The fenced `HTMLPreformatted` path writes raw text in a fence with no info string, which is also undecoded. An `&` written just before a code span is escaped by the lookahead, which is an over-escape that renders the same `&`, so it is harmless. Link destinations are decoded by CommonMark, and the `push_link_destination` arm handles them: the URL `?a=1&lt;b` keeps its literal `&lt;` where the predecessor turned it into `%3C`.

### 4. The backlog sentence and the retitle

Both are right. "Keep document text literal in Markdown conversion" describes the widened story, and the INT should apply it in every carrier at approval with the backlog sentence (`F-X330-design.md:256`). Two notes:
- The sentence's promise of "whitespace before a hyperlink" is met only once D1 is repaired.
- The S1 repair needs no new words, because the sentence already covers references in document text.

The HLD 10 sentence states the dialect, the reference rule and the code-span exclusion correctly.

## Not found

- **Option (a) evidence**: consistent. `optA` moves the second `fx203` whitespace expectation and the whitespace-only control, while (b) does not.
- **Samples**: byte-identical, with the 12 plain-`&` lines unchanged.
- **Hash harness**: unchanged.
- **S1 of pass 2**: closed by the quoted-heading `one_line` leg and K13.
- **Nitpick 1 of pass 2**: closed by K17. A page break in a heading is now a space.
- **Nitpick 2 of pass 2**: closed. The dialect is stated.
- **Panics**: none introduced. The character-index slicing in `push_escaped_text`, the field display arm and `push_link_destination` uses `char_indices` and `len_utf8`.

## Cleanup

The export and target were removed with `rm -r` after the runs.

Verdict: revise
