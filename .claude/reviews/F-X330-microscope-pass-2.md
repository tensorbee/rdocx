# F-X330, all aspects, pass 2

**Reviewed**: the uncommitted worker diff in `rdocx-s961-f-x330-claude`, branch `work/f-x330-claude`, claim Base e57d313a. 6 files, 904 insertions and 67 deletions: `crates/rdocx-html/src/markdown.rs` (462 lines changed), `crates/rdocx-html/src/lib.rs` (2), `crates/rdocx-html/tests/injection_test.rs` (29, new in pass 2), `crates/rdocx/tests/regression_test.rs` (408), `crates/rdocx-cli/tests/integration.rs` (51) and `docs/hld/10-bindings-spec.md` (19). `git diff` in the worker hashes to f987a56f...21c0de, equal to custody `pass2/F-X330-pass2.diff`, before and after this pass. `markdown.rs` hashes to 4065790b, equal to `pass2/mutants/markdown.fixed.rs`. The contract is plan revision 4 plus the INT clarification at canonical 159ecec5.

**Verdict**: 0 defects, 2 smells, 5 nitpicks

Line numbers below are in the worker tree.

## How this pass ran

Two exports of e57d313a under `/private/tmp/s961-f330-mx2-*`, one with the pass 2 diff (`markdown.rs` 4065790b) and one with the pass 1 diff (2630457f). Each had its own target, never the writer's. Toolchain 1.97.1, `--locked --offline --jobs 2`, the custody `env.sh`. A throwaway probe example in each export worked the same way as in pass 1. It built one paragraph through `OpcPackage`, wrote it with `Document::to_markdown` and read it with pinned pulldown-cmark 0.13.6 under `ENABLE_TABLES | ENABLE_STRIKETHROUGH`. It checked the blocks formed in six contexts and compared rendered text with document text, whitespace removed. This pass's probe added bold runs, multi-run complex field results with alternating formatting, `fldSimple` results and an `HTMLCode` code-span context. Everything was removed with `rm -r` afterwards.

Rerun in this pass on the pass 2 export, not consumed from custody:

- New body test, 5 passed with the `fx203_markdown` controls. `rdocx-html` gave 15, 9 and 1 passed. `rdocx --lib -- markdown fx217 roundtrip fx281_chart` gave 26 passed. The CLI binary gave 129 passed. The regression controls (`accepted_`, `every_exporter_writes_what_the_text_readers_read`, `fx203_markdown`, `unrendered_number_formats_survive_without_decimal_coercion`, `markdown_line_endings`) gave 42 passed.
- `cargo fmt --all --check` was clean. `cargo clippy -p rdocx-html -p rdocx -p rdocx-cli --all-targets --all-features -- -D warnings` was clean.
- `generate_all_samples` was run, and all 7 `.md` files are byte-identical to custody `samples-pred/`, which pass 1 had matched to an independent predecessor run. `hash_harness.py --check` reported 49 entries match. `prose_check.py` reported 0 violations on HLD 10.
- Fuzz, 6000 random documents over the six contexts, the same seeds on both builds. Pass 2 fails 94 and 77, pass 1 fails 154 and 154. Every pass 2 failure also fails on pass 1. None of the remaining pass 2 failures is a block or reference misreading. Each is one of two things. The first is a `Quote` paragraph split by a raw CR, the accepted split from the design reviews. The second is a bold `**` that renders literally next to punctuation, which is N5 and outside this diff.
- `escape_markdown_text` fuzz, 20000 strings, 0 failures.
- Reference-only corpus, 2500 documents. The text uses only `&`, `#`, `;`, `x`, `X`, digits, entity-name pieces and the three parts of `CounterClockwiseContourIntegral`, across runs, bold runs, symbols, comment references, hyperlinks, `fldSimple` and multi-run field results. Pass 1 and pass 2 output is **byte-identical** on the whole corpus. That is the evidence that the last-`&` rule and the field segment gathering preserve output. Targeted multi-segment field results also read as written on pass 2. Three plain result runs `x &`, `l`, `t; y` give `x \&lt; y`. `x &`, `#`, `60; y` give `x \&#60; y`. `x &`, `#x`, `3C` then text `; y` give `x \&#x3C; y`.

### Timing, debug build, `Document::to_markdown`, pass 1 against pass 2

| Shape | Pass 1 | Pass 2 | Output |
|---|---|---|---|
| 2000 links on one line | 7.52 s | 0.56 s | same FNV hash |
| 4000 links on one line | 29.02 s | 1.26 s | same |
| 2000 and 4000 links, each after a blank line and four spaces | 0.61 s, 1.34 s | 0.71 s, 1.30 s | same |
| one 400k and 800k `w:t` of `& ` | 2.63 s, 9.54 s | 1.15 s, 2.05 s | same |
| one 400k and 800k `w:t` of `&a` | 2.61 s, 4.15 s | 1.21 s, 2.13 s | same |
| 4000 and 8000 result runs alternating `&a` and bold `b` | 0.53 s, 1.24 s | 0.43 s, 0.86 s | same |
| fields each with `x &` then n alphanumeric result runs, the input 4 times larger | 40.1 s, 155.0 s | 43.0 s, 148.3 s | same |
| one 400k field result run | 1.85 s | 1.39 s | same |

Pass 2 grows linearly in every shape. The last row grows in step with the input on both builds, and the field code is linear per field, so that cost lies elsewhere and was not touched by this pass. The writer's claim stands.

### Mutants

The writer's K1 to K34 logs (`pass2/logs/mutants-red-legs.log`, `pass2/mutants/mutants.log`) record each mutant RED on the intended legs, with 34 restores to 4065790b. K3 is now the three-space delimiter offset, because pass 2's shared offset made the old K3 equivalent. My own mutants were applied with `sed` to 4065790b and run against the body test, the `markdown_` CLI tests, all of `rdocx-html` and `rdocx --lib`. Each body log shows `Compiling rdocx-html`. The file was restored to 4065790b and verified.

| Mutant | Change | Gate | Rendered effect, checked with the probe on a mutated build |
|---|---|---|---|
| P1 | field gathering stops after the first later segment, `ended = true \|\| ..` (`markdown.rs:1112`) | survives | result runs `x &`, `l`, `t; y` give `x &lt; y`, read as `x < y` |
| P2 | `#` counts as an ending character (`:1113`) | survives | result runs `x &`, `#`, `60; y` give `x &#60; y`, read as `x < y` |
| P3 | `heading_line` checks for a space only, not a tab (`:658`) | survives | `# a\t#`, which pulldown-cmark 0.13.6 still reads as `a\t#`. Equivalent under the pinned parser |
| P4 | the `start == 0 \|\| ends_with(line ending)` guard becomes `true` (`:592`) | survives | equivalent, see N1 |
| P5 | drop `content.is_empty() \|\|` (`:658`) | survives | equivalent, see N1 |

## Defects

None.

## Smells

### S1, the wider line-start escape now writes a visible backslash in multi-line code spans
`crates/rdocx-html/src/markdown.rs:521-528`, with the code-span writer at `:1023`

An `HTMLCode` run writes its raw text, including a line feed or carriage return the `w:t` holds, inside backticks (`:1023`). `escape_block_starts` then runs on the whole rendered segment. A backslash inside a code span is literal, so an escape there shows. Pass 1 already did this for a marker at column 0, as the predecessor did for LF. Pass 2's D1 repair looks past every leading space and tab (`:522`, `:528`), so it now also escapes markers that were inert in a plain paragraph. In this table, *pass 2 code span* and *pass 1 code span* mean the backtick span as each build wrote it:

| Context and code run text | Pass 1 | Pass 2 |
|---|---|---|
| Plain paragraph, `p ` then code `a&#10;&#9;# b` | pass 1 code span `` `a\n\t# b` ``, read `a \t# b` | pass 2 code span `` `a\n\t\# b` ``, read `a \t\# b` |
| Plain paragraph, code `a&#10;    # b` | read `a     # b` | read `a     \# b` |
| Plain paragraph, code `a&#13;&#9;- b` and `a&#10;&#9;1. b` | read as written | a `\` before `-` and before `.` |

This is a regression against both the predecessor and pass 1 for these inputs. In list items and quotes the same inputs were D1 shapes, a code span broken by a heading, so the old output was wrong there too. A fix that is right in every context is to write a line ending inside a code span as a space. CommonMark renders a code-span line ending as a space anyway, so the rendering is unchanged, block parsing never sees a new line, and no escape lands inside the span. That also closes the older column-0 case and the literal `<br>` that `one_line` puts inside a code span in a heading or cell. Either fix it here or file an F-ID. The input is an `HTMLCode` run whose text holds a raw line ending, which is uncommon.

### S2, the field segment gathering rule has no discriminating leg
`crates/rdocx-html/src/markdown.rs:1102-1124`, `crates/rdocx/tests/regression_test.rs:404296`

P1 and P2 above survive the full gate, and each lets a reference decode on the probe. Every field leg in the body test has a single result run: `EMPTYFIELD`, `FIELDAFTER`, `FIELDBEFORE` and `FIELDLAST` at `:404296`. The loop that walks later segments and stops at the first one holding a character that cannot continue a reference is never exercised with two or more segments. The behaviour itself is right, as the byte-identical reference corpus and the targeted multi-segment shapes show. Add one leg with a result split over plain runs, such as `x &`, `l`, `t; y`, and one with `x &`, `#`, `60; y`. They kill P1 and P2.

## Nitpicks

- `crates/rdocx-html/src/markdown.rs:592` and `:658`, two conditions cannot change the result. `opens_block` already returns `false` for text that does not end in a line ending, so the added `start == 0 || out[..start].ends_with(..)` guard is redundant (P4). The first `#` of a heading line is always escaped by `escape_line_start` before `heading_line` sees it, so `content.is_empty()` is unreachable from the writer (P5).
- `crates/rdocx-html/src/markdown.rs:658`, the tab case of the closing-sequence rule (P3) is untested. Pinned pulldown-cmark does not treat a tab-preceded `#` run as a closing sequence, but a spec renderer such as cmark-gfm, the HLD 12 validator, does. A `HEADHASH` variant with a tab would pin it.
- `docs/hld/10-bindings-spec.md:4677-4681` and canonical `.claude/plans/F-X330-design.md:276`, the plan's HLD impact still lists the CLI sentence that pass 2 removed under pass 1's N2. The F-X324 sentence already says the same thing, so the HLD reads correctly. The completion check of the HLD impact list should record that the item is met by the existing sentence, or the INT should strike it, so the contract and the HLD agree.
- `crates/rdocx-html/src/markdown.rs:523-527`, writer N4: a `Quote` paragraph's leading tab still becomes `> &#9;...`. That is acceptable to leave. The tab is real document text. After `> ` it reaches only 2 columns, so the reference is unneeded but renders the same character. HTML collapses leading paragraph whitespace, so nothing visible changes. The four-space form is needed and is handled by the same path. Fixing the tab case alone would mean passing the prefix width into escaping, which is more structure than the result is worth.
- `crates/rdocx-html/src/markdown.rs:1201-1210`, outside this diff. Bold next to punctuation can render its `**` literally. Examples are a bold `&` followed by plain `b`, written `**&**b`, and `m**CounterContourIntegral&**q`. A closing `**` preceded by punctuation and followed by a letter does not close. All of the fuzz's remaining text failures have this shape, identical on pass 1. `render_inline` is not touched by F-X330, so this is a separate F-ID if wanted.

## Not found

- **D1 closure**: on pass 2 none of the pass 1 shapes forms a block. That covers bullet item CR, LF and `<w:br/>` before a tab and `#`, `-`, `1.`, `+`, `>` or `===`, the same in a `Quote` paragraph, items and headings that start with a tab or four spaces before a marker, and heading tab `#`. The body test pins each (`ITEMCR` to `ITEMTAB`, `QUOTELINES`, `QUOTESETEXT`, `QUOTETABCR`, `HEADMARK`). On a line that opens a block, indentation below four columns holds spaces only, so moving the offset past tabs changes nothing there. The delimiter rule shares `rest` and still escapes the first non-whitespace character.
- **S1 of pass 1 closure**: `escape_open_indent` reads only trailing spaces and tabs, and its only scan, `opens_block`'s previous-line `rsplit`, runs only when the trailing whitespace follows a line ending, and each such scan is bounded by text that segment added. The last-`&` rule is exact: a reference holds no `&`, so an earlier `&` is decided inside its own text. The field gathering stops at the first segment holding a non-alphanumeric character other than `#`, and `starts_reference` never reads past such a character. Byte-identity holds by argument, on the 2500-document corpus and on every timing shape.
- **S2 of pass 1 closure**: `Issue #`, `C #`, `Title ##` (quoted) and `a \t ##` keep their `#`. A leading page break in an item is dropped, and the item stays an item. Chart cells and titles write CR, LF and CRLF as one `<br>`, pinned by the new chart test. The `one_line` trim deviation restores the predecessor's cell output for a page break at a cell edge (`CELLPAGE`) and fixes the same edge in headings (`HEADLEADPAGE`), both checked.
- **S3 of pass 1 closure**: K21 to K26 are my M1, M10, M2, M3, M4 and M6, and the logs show each RED on `MOREREFS`, `LONGREF` or the CRLF heading and cell legs.
- **HLD**: the rewritten Word Markdown paragraph (`docs/hld/10-bindings-spec.md:5255-5272`) matches the code. It covers the opening-line reference, markers after any spaces and tabs on other lines, the first non-whitespace delimiter character, `&` in text and destinations, the `<br>` rule for headings, body cells, chart cells and titles, page breaks as spaces in headings and body cells, the kept closing `#` and the dropped leading page break in items.
- **panics**: `line[1..]` and `replace_range(start..start + 1)` still start at an ASCII whitespace byte. `line.insert(content.len(), '\\')` is at a `#` boundary. `text[at + 1..]` follows `&`. No `unwrap` or `expect` was added.
- **structure**: no new trait, module, generic or feature. `heading_line` replaces three call sites with one helper. The new chart test sits in the existing `injection_test.rs` binary, so no test binary was added.
- **ordinary documents**: the 7 samples are byte-identical. Ordinary prose, pipes, tabs inside lines, numbered text and tables are unchanged, apart from the accepted `AT\&T;` (pinned by `SEMI`) and over-escapes of deep-indent markers, such as `    \# x` in `DEEP`, which render the same.
