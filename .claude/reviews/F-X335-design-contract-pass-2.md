# F-X335, design contract, pass 2

**Halted against revision 2 (sha256 9a096c6b) at the INT's request.** The drafter found a defect in revision 2, emphasis on both sides of an empty `w:hyperlink`, and the INT ruled it into F-X335 as revision 3. This pass stopped launching runs at that point. It records only what was observed before the halt. A fresh pass 2 runs on revision 3.

**Reviewed**: `~/rdocx-temp-custody-20261112/s961-f335-design-1/F-X335-design.md`, revision 2, status draft, sha256 9a096c6b, confirmed before any run, 335 lines. Also reviewed: its prototype `r2/probes/markdown.fix.rs` (de265d05, as `r2/probes/f335-fix.diff`, 3cbd3865), the change from revision 1 `r2/probes/f335-rev1-to-rev2.diff` (099fd8f9), the test diffs `r2/probes/f335-body-test.diff` (68d9d947) and `f335-rdocx-html-lib.diff` (81947547), and the mutant diffs in `r2/probes/mutants/`. Each hash matches `r2/logs/artifact-sha256.txt`. INT rulings Q-F335-1 to Q-F335-6 are treated as settled.

**Verdict**: 0 defects, 0 smells, 2 nitpicks, from the runs completed before the halt. The empty-hyperlink defect is the drafter's finding, not this pass's, and is not counted here.

## How this pass ran

Three scratch exports of the plan's pin 87e1958c were made with `git archive` under `/private/tmp/s961-f335-c2-*`, each with its own `CARGO_TARGET_DIR`. Toolchain 1.97.1, `--locked --offline --jobs 2`, `RUST_MIN_STACK=8388608`.

- **Fix export.** The three revision 2 diffs, applied with `patch`, giving `markdown.rs` de265d05. The designer's probe and my own pulldown-cmark judge were added as untracked examples.
- **Predecessor export.** The body test only, with the one moved regression line set back to `**left****field****right**`. Its `markdown.rs` is cba56df8.
- **Harness export.** The prototype with my own untracked `#[cfg(test)]` module, independent of the designer's `space.rs.txt`. It calls `render_inline` on generated pieces and dumps the Markdown and the expected marks per character.

The two judges:
- an rdocx example over pulldown-cmark 0.13.6 with the importer's options
- a Python reader over cmark-gfm 0.29.0.gfm.13 through the `cmarkgfm` 2025.10.22 binding

The binding's wheel was fetched with `pip download -d` into scratch only. Its sha256 is 974eb8a6, equal to the plan's. Cases whose output has two code spans touching are skipped (Q-F335-6, F-X337).

I also checked the pin claim. Between c636b28d and 87e1958c no file under `crates/rdocx-html`, `crates/rdocx/tests/regression_test.rs`, `crates/rdocx/src/html.rs`, `crates/rdocx/examples` or HLD 10 changed. From 87e1958c to the current canonical a2b3c903, only plans, reviews, HLD 14 and the sprint files changed. F-X337 is registered at 90575e47, which is an ancestor of a2b3c903.

## Observed before the halt

| Claim | Plan | This pass |
|---|---|---|
| Predecessor body test | 2448 of 9263 lose emphasis, 5 passed, 1 failed | Same, first case `**x****b**` |
| Fixed body test, `rdocx-html` | 6 passed, then 15, 9, 1 | Same |
| Matrix and three fuzz seeds, fix | 0 failing | 0 in both validators, 822 matrix cases with HTML emphasis, as the plan says |
| Matrix, predecessor | 2080 of 7260 | Same in both validators |
| D1's paragraph (`r2/probes/d1.xml`) | `**a**_&_<strong><del><em>&</em> a</del></strong>` | Same, read as written |
| Controls on the fix | lib 26, regression 43, CLI 129 | Same |
| fmt, strict clippy on `rdocx-html`, `rdocx`, `rdocx-cli` | clean | clean |
| Samples, hash harness | 7 byte-identical, 49 match | 7 byte-identical to `out/samples-pred/`, 49 match |

The fix in my own harness spaces, in failing cases:

| Space | Cases judged | pulldown-cmark | cmark-gfm |
|---|---|---|---|
| a, exhaustive, 1 to 3 cores, `a`, `&`, `\*`, `\_`, `` `c` ``, `a&`, 8 mark sets, 4 separators | 1,775,282 (3,454 skipped) | 0 | 0 |
| b, exhaustive, 1 to 4 cores, `a`, `&` | 4,260,880 | 0 | 0 |
| random, seed 2026, 2 to 8 cores, strikethrough at 50 percent | 1,992,269 (7,731 skipped) | 0 | 0 |
| random, seed 335, 2 to 6 cores, strikethrough at 75 percent | 996,621 (3,379 skipped) | 0 | 0 |
| c1, exhaustive, 5 cores of `&`, 8 mark sets, 4 separators, a hard boundary allowed at either edge | 33,554,432 | 0 | not run |

Spaces a and b are the same definitions as my pass 1 and the plan's. My two random spaces use my own generator, not the plan's r and s, so the counts differ from the plan's but the result is the same. Space c1 is new. It holds every paragraph of five punctuation cores, which are where every delimiter run can both open and close, and so where the rule of three bites.

**Not reached before the halt:**
- two more exhaustive spaces, already dumped but not judged: c2 (5 cores of `a` or `&` with no separator or a hard boundary, 16,777,216) and c3 (5 cores of `&` or `\_`)
- a 12-core strikethrough-weighted random space
- my own re-screen of K7, K8, K12 and K13

The designer's logs (`r2/logs/mutants-summary.log`) were read but not rerun here. They record K7 RED on 276, 398 and 713 cases in spaces b, r and s, and K8 changing 356, 477 and 312 outputs with no failure.

## The narrowed rule (Q-F335-5)

No counterexample was found in any space above, including the 33.5 million paragraphs of c1.

The argument also holds on reading the code. `delimiters_hold` walks the runs at one boundary, with closers before openers. Runs of one character at a boundary can only be separated by an HTML tag or a run of another character.

- **A run that both closes and opens has length 3.** Two marks share each of `*` and `_`, and rule 2 forbids a mark closing and reopening in one run, so the only such runs are an italic closing beside a bold opening, or the reverse. By the rule of three, 3 + 1 and 3 + 2 can pair, so carrying such a run is required.
- **A run that only opens can be ignored.** If it opens one mark, the later run holds the other mark, so the pair is 1 + 2 and the rule of three refuses it. If it opens both marks, no later run of that character can exist at the boundary.
- **A later run cannot close.** Closers come first, so a later run is only an opener.

So carrying only the close-and-open runs is complete for pairing within one boundary. Pairing across boundaries stays covered by `enclosed`.

This reasoning, and every space above, stays inside `render_inline`. It does not cover adjacency that `push_inline` builds when it joins separately rendered link segments. The drafter's empty-hyperlink case lives there: italic `a`, an empty hyperlink, italic `b`, written `*a**b*`. Revision 3 should give that level its own leg, as the second nitpick says.

## Defects

None observed.

## Smells

None observed.

## Nitpicks

- `F-X335-design.md:291`, the HLD 14 sentence says "Widened on 2026-11-13 by the design". The `_` rung was proposed in revision 1 on 2026-11-13 but accepted under Q-F335-1 on 2026-11-14. The sentence should carry the date the INT applies it.
- My contract pass 1, "Checked and not found", judged hyperlink boundaries safe because the reader sees `[`, `]` and `)` beside the delimiters. That reasoning assumed a link writes its brackets. An empty `w:hyperlink` writes nothing, so the two separately rendered segments on either side touch, which is the drafter's `*a**b*`. The harness in this pass and the plan's harness both call `render_inline` directly. Neither can reach a shape that `push_inline` assembles from several segments. Revision 3's evidence should include a document-level or `push_inline`-level leg for segments that touch: an empty link, and a link whose text is only whitespace or renders empty.

## Open questions

All settled by the INT (Q-F335-1 to Q-F335-6). Nothing new is raised.
