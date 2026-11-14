# F-X335, design contract, pass 1

**Reviewed**: `~/rdocx-temp-custody-20261112/s961-f335-design-1/F-X335-design.md`, revision 1, status draft, sha256 cf93b0ec, 278 lines. Also reviewed: its prototype `probes/markdown.fix.rs` (8f56d6f3, as `probes/f335-fix.diff`), the test diffs `probes/f335-rdocx-html-lib.diff` and `probes/f335-body-test.diff`, the K1 to K11 mutant diffs, `probes/f335probe.rs` and `probes/check.py`. The backlog entry is `### F-X335` in `docs/hld/14-development-backlog.md:9600-9608`. Code and line citations are at canonical a6ab74da unless they name a custody file. `crates/rdocx-html/src/markdown.rs` there is cba56df8, equal to the plan's pin.

**Verdict**: 1 defect, 1 smell, 3 nitpicks

## How this pass ran

Three scratch exports of a6ab74da were made under `/private/tmp/s961-f335-cp1-*`, each with its own target. Toolchain 1.97.1, `--locked --offline --jobs 2`, `RUST_MIN_STACK=8388608`.

- **Fix export.** The prototype diff, the moved `lib.rs` expectations, the body test diff and the designer's probe.
- **Predecessor export.** The body test only, with the one moved regression line set back to `**left****field****right**`.
- **Brute-force export.** The prototype with an untracked `#[cfg(test)]` module appended to `markdown.rs`. It calls `render_inline` directly on generated pieces and dumps `key`, expected marks per character and the written Markdown.

Two independent judges read those dumps:
- an untracked rdocx example that reads with pulldown-cmark 0.13.6 under `ENABLE_TABLES | ENABLE_STRIKETHROUGH`
- a Python reader over cmark-gfm through the `cmarkgfm` 2025.10.22 binding, which reports 0.29.0.gfm.13

The binding's wheel was fetched into scratch with `pip download -d`, never into the repository. Its sha256 is 974eb8a6, equal to the plan's. The canonical repository's status stayed clean throughout. All scratch, including the wheels and the virtualenv, is removed with `rm -r`.

The brute-force spaces:

- **Space a, exhaustive.** 1 to 3 cores. Each core is one of `a`, `&`, `\*`, `\_`, a code span `` `c` `` and `a&`, with any of the 8 bold, italic and strikethrough combinations. Between cores there is no separator, a hard boundary, a whitespace gap, or both. 1,778,736 cases.
- **Space b, exhaustive.** 1 to 4 cores of `a` or `&`, all 8 mark combinations and the same separators. 4,260,880 cases.
- **Space r, random.** 2,000,000 seeded cases of 1 to 8 cores over space a's alphabet, with hard boundaries allowed at both edges.

Two cores that are both code spans and sit next to each other read as one span in every build, so those cases are excluded and reported as a nitpick. That is 3,454 cases in space a, identical in the predecessor.

## Diagnosis

Confirmed against the code. At a6ab74da, `render_inline` (`crates/rdocx-html/src/markdown.rs:1208-1215`) splits the pieces at every empty piece and renders each slice with `render_inline_segment`. That function takes its `before` and `after` from its own cores only (`:1298-1303`). So a boundary at the edge of a slice is judged as `None`, which `Flank::of` reads as whitespace (`:1373-1381`). The flanking logic itself exists, so the backlog's "without checking the CommonMark flanking rules" is wrong, as Q-F335-3 says.

Empty pieces come from:
- complex fields and breaks in `collect_run_pieces`
- `fldSimple`, content control, insertion and custom XML owners through `projected_boundaries` (`:783`)

The three named failing shapes reproduce. `**&**a`, `**a****b**` and `*i**x*` each lose emphasis in pulldown-cmark. The four-segment `**A****B****C****D**` reads `<strong>ABC****D</strong>` in cmark-gfm, and its pulldown-cmark reading also keeps a literal `****`.

## Evidence reproduced

| Claim | Plan | This pass |
|---|---|---|
| Predecessor body test | 2447 of 9261 lose emphasis, 5 passed, 1 failed | Same: 2447 of 9261, first case `**x****b**` |
| Fixed body test, `rdocx-html` | 6 passed, then 15, 9, 1 | Same |
| Matrix, predecessor | 2080 of 7260 in both validators, the same cases | Same: pulldown 2080, cmark-gfm 2080 |
| Fuzz, predecessor, seed 2026 | 1237 (pulldown 998, cmark-gfm 1188) | Same. Seeds 7 and 911 give 1234 and 1227 |
| Matrix and three fuzz seeds, fix | 0 failing | Same, 0 in both |
| Controls on the fix | lib 26, regression 43, CLI 129 | Same |
| fmt, strict clippy | clean | clean |
| Samples, hash harness | 7 byte-identical, 49 match | 7 byte-identical to `out/samples-pred/`, 49 match |
| Import round trip (A6) | predecessor `leftcontrolinserted****right`, option A eight `dropped raw Markdown HTML`, plan form `leftcontrolinsertedright` with no diagnostic | Same |

My own spaces, read by both judges after excluding the adjacent code spans:
- The predecessor fails 225,534 of 1,775,282 in space a.
- The prototype fails none in space a.
- The prototype fails **276 of 4,260,880 in space b**, in both pulldown-cmark and cmark-gfm.
- The prototype fails **368 of 1,993,248 in space r**.

That last result is D1. Timing was not rerun.

## Defects

### D1, a mark that closes and reopens across an HTML tag at one boundary still loses emphasis
`probes/markdown.fix.rs:1494-1503` and `:1517`, plan Approach rules 1 and 2 (`F-X335-design.md:58-59`), A1 and A4 (`:161`, `:164`)

A real document reproduces it. The paragraph holds:
- a bold run `a`
- a `fldSimple` whose result is an italic `&`
- a bold, italic and strikethrough run `&`
- a run ` `
- a bold strikethrough run `a`

The prototype writes `**a**_&___<del>_&_ a</del>__`. Both validators read the `&` and the `a` after the field without bold, and print `__` twice as literal text. The predecessor fails the same paragraph differently, as `**a***&*<strong>...`.

At the boundary after the field, the tokens are:
1. italic `_` closing
2. bold `__` opening
3. strikethrough as `<del>`, which is in HTML form
4. italic `_` opening

`delimiters_hold` groups tokens into runs between HTML tokens. That gives a run `___`, which closes italic and opens bold, and a separate run `_`, which reopens italic.

- **The close-and-reopen rule** (`:1494-1503`) only looks inside one run, so it does not see italic closing in the first run and opening in the second.
- **The enclosing-span rule** (`:1517`) uses `enclosed`, which lists only spans open across the boundary (`:1354-1357`), not the bold that opened in the earlier run.

The second run is a `_` between `>` and `&`, so it can both open and close. The reader pairs it with the `__` left from the length-3 run, because 3 + 1 is not a multiple of three. That breaks the bold.

Every one of the 276 exhaustive and 368 random failures has this shape: `<del>` followed by a `_` run at a boundary where a same-character run opened earlier. None of the design's corpora reached it. The matrix has no strikethrough, and the random leg puts strikethrough, bold and italic at one hard boundary too rarely.

The plan's promise that every run reads as emphasis for every neighbour class, under both validators (A1, A4), is therefore not met by the prototype. A shipped fix is not complete without the repair. Two repairs were tried in scratch, with nothing tracked changed:

- **Carry openers across runs.** Carry the delimiter characters of runs that open earlier at the same boundary into the enclosing-span check for later runs. This gives 0 failures in all three spaces under pulldown-cmark. It changes the prototype's output in 34,216 cases of space a and 97,988 of space b, mostly by taking more `_` or HTML.
- **Apply close-and-reopen across the token list.** Apply the rule to the whole token list at a boundary rather than per run, ignoring HTML tokens. It also gives 0 failures, but it changes 348,744 outputs in space a and 1,166,519 in space b. It forbids the intended `**b**__x__**b**` alternation, where bold closes as `**` and reopens as `__`, so it is too broad and is not recommended.

The first repair is the better starting point. The designer may find a narrower rule with a smaller output change, for example carrying an opener only when it reopens a mark an earlier run closed.

Either way, add the reproduced paragraph as an exact-form leg (A7). Re-screen K1 to K11 afterwards.

## Smells

### S1, the evidence corpora cannot reach the shapes the plan's own rules are about
`F-X335-design.md:157`, `:164`, `:203`, Test plan rows at `:219` and `:226`

The plan treats the matrix plus three 6000-paragraph seeds, and 90,000 more for K7, as enough to call A1 and A4 met and K7 and K8 unreachable. The matrix has no strikethrough and puts one target run between fixed neighbours. The random leg draws 27 tokens over 7 mark sets and 4 holders, so strikethrough, bold and italic meeting at one hard boundary next to punctuation is rare. That is why D1 escaped.

A small exhaustive space over `render_inline` alone reaches these shapes in seconds and runs without building documents:
- 4 cores of `a` or `&`
- all 8 mark sets
- the four separator kinds

It also answers Q-F335-4 directly:
- K7's output differs from the prototype's in 492 cases of space b, and K8's in 356.
- So neither guard is dead.
- Every differing case reads correctly under both validators for both builds, so in that space they are equivalent in rendering.

The cheapest repair is a rendering-only exhaustive leg next to the body test. Keeping it as design evidence that is rerun after the D1 repair would also do. Either way the plan should stop saying K7 and K8 guard a shape "not proven unreachable" and record what the exhaustive space shows.

## Nitpicks

- `F-X335-design.md:163`, A3 moves five expectations, but only two change what a reader sees. `lib.rs:683` reads `leftcontrolinserted****right` and `lib.rs:685` reads `ABC****D` today. The three-segment forms at `lib.rs:679`, `:680` and `regression_test.rs:404118` already read as bold in both validators, and move only because the uniform rule writes `__` there. The Problem section hints at this. A3 itself should say three moves are rendering-neutral, so the commit body does not claim five fixes.
- `F-X335-design.md:205`, Omitted axes says code spans "read as punctuation as before". That is correct, and space a confirms it with code cores beside every neighbour class. Two code spans side by side, such as `HTMLCode` runs in two owners, are written `` `c``c` `` and read as one span with literal backticks in both builds and both validators. That is outside this story. It is worth an F-ID, or a sentence in Omitted axes.
- `F-X335-design.md:151`, the Evidence method calls 0.29.0.gfm.13 "the version HLD 12 and F-X276 pin". The version is the same, but the pin is the executable sha256 f05a86b6. The sentence should say the leg is the same library version through a different artefact, as Q-F335-2 already does, so a later reader does not take the binding for the pin.

## Checked and not found

- **The one-pass rule for each boundary kind.**
  - *Complex fields, simple fields, content controls, tracked insertions and custom XML* all become empty pieces, and the prototype treats them alike. The brute force exercises a hard boundary between any two cores, at either edge and next to a whitespace gap.
  - *Nested fields* only add more empty pieces, and consecutive ones collapse to one hard boundary.
  - *Tracked deletions* leave the accepted view, so no piece remains to judge.
  - *Line breaks* are a hard boundary on each side of a whitespace gap. Page breaks split segments before `render_inline`.
  - *Hyperlinks* are separate segments. The reader sees `[`, `]` and `)` beside the delimiters, which are punctuation. For `*` and `_` that is never stricter than the whitespace edge the writer assumes, because an opener after punctuation and a closer before punctuation flank either way.
  - *Code spans* are cores that begin and end with a backtick. Space a shows them correct beside every class.
- **F-X330's escapes.**
  - `escape_block_starts` inserts `\` before a marker, so the character next to a delimiter is unchanged.
  - The `&#9;` or `&#32;` reference turns a leading whitespace into `;` before an opener at the start of a block-opening line. For `*` and `_` an opener after punctuation flanks wherever it flanks after whitespace, and nothing is open at a paragraph's first line.
  - `one_line` turns `  \n` into `<br>`, and cells turn `|` into `\|` after `render_inline`. In each case the reader sees punctuation where the writer assumed whitespace or the same character, which leaves every judgement unchanged.
- **The `_` rung.** `can_open` and `can_close` (`markdown.fix.rs:1512-1514`) match CommonMark rules 2, 6, 3 and 7 for `_` and `__`.
  - Document underscores are always written `\_`, and the reader takes the escaped character as punctuation beside a delimiter run, as `Flank::of` does.
  - A `_` delimiter next to a `*` run, an HTML tag or `\_` is judged with punctuation on that side.
  - Intraword `_` falls to HTML, as A1 expects.
  - Within space a, which covers `\_` and `\*` neighbours, no `_` placement fails. The only `_` failures anywhere are D1's, where the shape is a pairing across runs, not intraword.
- **Termination and cost.**
  - Each span escalates at most twice.
  - A move re-pushes only the boundaries of that span, and each boundary lies inside at most three spans.
  - The pending list empties.
- **Structure.** One private enum replaces a boolean, and no trait, generic, module or file is added. `render_inline_segment` is folded into `render_inline`.

## Open questions, recommendations

- **Q-F335-1, accept `_` before HTML.** HTML-only fallback (option A) makes ordinary bold across fields, controls and insertions import with no bold. That is a regression for the three-segment form, which reads as bold today, and this pass reproduces it. The `_` rung keeps those forms pure CommonMark. Answer it together with D1, because the repair adds HTML in some shapes.
- **Q-F335-2, accept the binding as this story's cmark-gfm leg.** The library version is the same and the wheel hash is recorded, but the leg is not the pin. Keep the custody probe and checker to rerun at the final gate. Restore the pinned executable leg when it is back in custody, and fix the wording per the third nitpick.
- **Q-F335-3, correct the backlog sentence as HLD impact proposes.** The diagnosis is confirmed above.
- **Q-F335-4, keep both K7 and K8.** Neither is dead, since each changes output in hundreds of exhaustive cases. Both are equivalent in rendering in this pass's spaces. K7's rule is the one D1 shows to be too narrow, and its widened form is likely to become killable by the D1 leg. Re-screen both after the repair and record the result in the Test matrix.
