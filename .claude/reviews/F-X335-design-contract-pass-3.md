# F-X335, design contract, pass 3

**Reviewed**: `~/rdocx-temp-custody-20261112/s961-f335-design-1/F-X335-design.md`, revision 3, status draft, sha256 debcd487, 374 lines, confirmed before any run. Also reviewed:
- its prototype `r3/probes/markdown.fix.rs` (07ccb427), as `r3/probes/f335-fix.diff` (60500983)
- the change from revision 2, `r3/probes/f335-rev2-to-rev3.diff`, which touches only `collect_paragraph_text`
- the test diffs `r3/probes/f335-body-test.diff` (dd8bd224) and `f335-rdocx-html-lib.diff` (81947547)
- the zero-width harness `r3/probes/zspace.rs.txt` with its judges `f335zjudge.rs` and `zjudge.py`
- the mutant diffs K14 to K16

Each hash matches `r3/logs/artifact-sha256.txt`. The INT rulings Q-F335-1 to Q-F335-6 are treated as settled. This file is the third contract pass, written after the halted pass 2.

**Verdict**: 0 defects, 1 smell, 3 nitpicks

## How this pass ran

Three scratch exports of canonical 9eeeec64 were made with `git archive` under `/private/tmp/s961-f335-c3-*`, each with its own `CARGO_TARGET_DIR`. Toolchain 1.97.1, `--locked --offline --jobs 2`, `RUST_MIN_STACK=8388608`.

- **Fix export.** The three revision 3 diffs, applied with `patch`, giving `markdown.rs` 07ccb427, plus the designer's document probe and zero-width judge as untracked examples.
- **Predecessor export.** The body test only, with the one moved regression line set back to `**left****field****right**`. Its `markdown.rs` is cba56df8.
- **Sweep export.** The zero-width harness appended to `rdocx-html`'s `lib.rs`. It ran under these `markdown.rs` variants: the fix, the predecessor, and the K14, K15 and K16 mutants.

The cmark-gfm judge is the `cmarkgfm` 2025.10.22 binding of library 0.29.0.gfm.13. Its wheel was fetched with `pip download -d` into scratch only, sha256 974eb8a6. The canonical repository's status stayed clean.

The machine ran at a load average of 75 to 86 during this pass, so the sweep was cut to the runs that settle the claims. Each cut is listed below.

On the pin: from 16a61e2b to 9eeeec64, the only changes outside the plan's declared scope are F-X329's, in `crates/rdocx/src/document.rs`, `field.rs` and `template.rs` (fragment and template code) and `crates/rdocx/tests/integration_test.rs`. None of them reaches the Markdown writer. HLD 10 gains two lines above the Word Markdown paragraph, as the plan says.

## Reproduced

| Claim | Plan | This pass |
|---|---|---|
| Predecessor body test | 2457 of 9283 lose emphasis, 5 passed, 1 failed | Same, first case `**x****b**` |
| Fixed body test, `rdocx-html` | 6 passed, then 15, 9, 1 | Same |
| Matrix and three fuzz seeds, fix | 0 failing | 0 in both validators, 822 matrix cases with HTML emphasis |
| Zero-width space e, fix | 0 and 0 of 731,710 | 0 and 0 |
| Zero-width space g, fix | 0 and 0 of 219,510 | 0 and 0 |
| Zero-width space l, fix | 0 and 0 of 170,310 | 0 and 0 |
| Zero-width space r, fix | 0 and 0 of 400,000 | 0 and 0 |
| Zero-width space l, predecessor | 41,490 and 48,564 failing | 41,490 and 48,564 failing |
| K14 in space l | 68,382 differ, 44,094 and 52,176 failing | 68,382 differ, 44,094 and 52,176 failing, killed |
| K15 in space l | 30,656 differ, 0 failing, killed on exact forms | 30,656 differ, 0 failing in both validators |
| K16 in space l | 35,082 differ, 21,597 and 26,061 failing | 35,082 differ, 21,597 and 26,061 failing, killed |
| Controls | lib 26, regression 43, CLI 129 | Same |
| fmt, strict clippy | clean | clean |
| Samples, hash harness | 7 byte-identical, 49 match | 7 byte-identical to `out/samples-pred/`, 49 match |

**Not rerun because of the load:**
- the predecessor in spaces e, g and r
- K14 to K16 in space e
- revision 2's own sweep
- revision 2 against the revision 3 body test

K14 is revision 2's behaviour for this path, so its space l run stands in for revision 2 there. The designer's logs for the skipped runs were read but not reproduced.

## Additional zero-width items

The coordinator's list was swept with the document probe at `Document::to_markdown`. Each item sat between `a` and `b`, both marked bold, italic, strikethrough, or bold and italic. That is 27 items and 108 paragraphs, read by both validators. **All 108 read as written in both.** The items were:

- **Fields:** a complex field with no `separate`, all `fldChar` and `instrText` in one run, a result made only of an empty run, a nested empty field
- **Ranges and markers:** `w:permStart` and `w:permEnd`, `w:moveFrom` holding text, `w:moveTo` holding an empty run, the four move range markers
- **Math:** an empty `m:oMath` and an empty `m:oMathPara`
- **Ruby:** a `w:ruby` run
- **Content controls:** a `w:sdt` showing only placeholder text, a `w:sdt` with no content
- **Nested and wrapped links:** an empty hyperlink nested inside a hyperlink with text, and empty hyperlinks inside an insertion, a content control and a smart tag
- **Hyperlinks holding nothing visible:** hyperlinks holding deleted text, a `w:moveFrom`, only a bookmark, a `w:lastRenderedPageBreak`, an empty run inside `w:dir`, or an empty `HTMLCode` run
- **Other:** a bare `w:lastRenderedPageBreak` run, an anchor-only empty hyperlink, an empty `w:dir`, an `annotationRef` run

The non-owner items leave the text in one span. Examples are `*ab*` for a permission range, move markers, empty math and `w:moveFrom`. Owner items that write nothing give `*a*_b_`. The nested link gives `*a*[LM](https://example.com/)*b*`. No other item causes a separate segment. `collect_paragraph_text` starts a new segment only at a change of hyperlink target, and push_inline splits only at a page break, which writes a thematic break between paragraphs. So rule 5's test, a link segment whose pieces are all empty, covers every way two separately rendered segments can touch.

## The 44,084 changed outputs and the link merges

**Link merges lose nothing the writer writes.**
- `hyperlink_map` keeps only the URL resolved from `r:id` through `safe_url` (`markdown.rs:760-775`).
- The Markdown writer writes no title or tooltip.
- A `w:anchor`-only hyperlink has no `r:id`, so it is not a link in the output at all, and it never causes a split. The probe confirms this: `*ab*`.
- The predecessor already writes two adjacent hyperlinks with the same URL as one link, because consecutive runs with an equal target share a segment. Rule 5 makes the output independent of an empty hyperlink sitting between them.
- A different-URL empty link between two same-URL links wrote no brackets and so carried no visible target.

**Emphasis changes are acceptable in rendering, but not all are neutral on import.** See S1.

## Defects

None.

## Smells

### S1, some outputs that read and imported correctly now take HTML, which the importer drops, and the plan describes them as rendering-neutral
`F-X335-design.md:227`, `:229`, with rule 5 at `:72`

The plan says the 44,084 space e outputs that changed while already reading correctly are "delimiter runs that read correctly only by the rule of three's crosswise pairing, such as `***a*****a**` becoming `***a***__a__`, and 2000 cases where two hyperlinks to one URL around an empty hyperlink become one link." Its own change log, `r3/logs/space/rev3-vs-rev2-correct-changes.log`, also lists HTML forms. For example `***a*****a**a` becomes `***a***<strong>a</strong>a`, and `**a*****a***a` becomes `**a**<strong><em>a</em></strong>a`.

A real document reproduces it. A bold italic `a`, an empty hyperlink, a bold `a` and a plain `a` are written `***a***<strong>a</strong>a`. `Document::from_markdown` of that keeps bold only on the first `a`, with two `dropped raw Markdown HTML` diagnostics. Revision 2's form for the same document, `***a*****a**a`, imports with both `a`s bold and no diagnostic.

Measured in space l, against K14, which is revision 2's behaviour for this path:
- revision 3 writes HTML emphasis where revision 2 wrote none in 30,948 cases
- revision 2's form reads correctly under pulldown-cmark, the importer's parser, in 13,404 of them
- so 13,404 paragraphs that imported with their marks now lose them

The same holds since revision 1 for empty fields, content controls and insertions. The `fldSimple` form of the paragraph above gives the same `***a***<strong>a</strong>a`.

This is not a reason to change rule 5. K15, which joins the text either side of an empty link with no boundary, is also valid in rendering in all 30,656 of its differing space l cases. But it moves the HTML rather than removing it:
- it avoids HTML in 4,304 cases, 3,504 of them `<del>`
- it adds HTML in 4,392, such as `**a<em>a</em>**` where revision 3 writes `**a**___a___`

So neither rule dominates. Q-F335-1 chose the `_` rung precisely so that emphasis across owners still imports. The plan should therefore:
- state, in Evidence method and Semver, that a share of the changed outputs move from correct Markdown to HTML and lose their marks on import, with the space l count or a space e count
- add one importer leg (A6 or a new A-ID) on such a shape, so the trade is pinned
- have the INT accept the trade

Otherwise the plan says less about its import behaviour than it changes.

## Nitpicks

- `F-X335-design.md:315`, the Test plan's mutant row covers K1 to K16 but its expected result names only K1 to K13. It should add "K14 to K16 RED, K15 on the exact forms", matching the Test matrix at `:287-289`.
- Outside this story, two content gaps showed up in the item sweep. Both are pre-existing and read the same in every build:
  - a `w:ruby` run writes neither its base text nor its annotation, so `a`, ruby with base `q`, `b` is written `*ab*` and the `q` is lost
  - an empty `HTMLCode` run writes a literal two-backtick code span, as `*a*[``](https://example.com/)*b*`
  - The second belongs with F-X337's code-run work. The first has no owner yet.
- `F-X335-design.md:19`, the Pin says 9eeeec64 "changes no other file in scope". That is true for the declared scope list, but 9eeeec64 also changes `crates/rdocx/src/document.rs`, `field.rs`, `template.rs` and `crates/rdocx/tests/integration_test.rs` for F-X329. A clause saying those changes lie outside the Markdown path would let the next reader skip the check.

## Checked and not found

- **Rule 5's code** (`r3/probes/f335-rev2-to-rev3.diff`).
  - A link segment whose pieces are all empty, including a segment with no pieces, is popped only when the target changes.
  - The previous segment then continues with an empty piece if it has the incoming target, or a new segment starts.
  - Two empty links in a row pop in turn.
  - An empty link at the paragraph's start leaves the initial plain segment to continue. One at the end writes nothing.
  - An anchor-only or unsafe link maps to `None` and is never popped, which is right because it never split anything.
  - Pieces are gathered in the same order and written once each, so the per-character work is unchanged.
- **The narrowed D1 rule, K1 to K13 and the `render_inline` spaces.** Revision 3 does not touch `render_inline` or `delimiters_hold`, and the fix's matrix and fuzz outputs match revision 2's verdicts.
- **Contexts.** Headings, list items, quotes and cells call the same `collect_paragraph_text`. Nothing in rule 5 depends on the context.
- **Structure.** No new type, trait, module or file is added. The segment list is a local `Vec` with an inferred type, after clippy rejected the annotated one.
