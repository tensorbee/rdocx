# F-X330, all aspects, pass 1

**Reviewed**: the uncommitted worker diff in `rdocx-s961-f-x330-claude`, branch `work/f-x330-claude`, claim Base e57d313a. 5 files, 694 insertions and 66 deletions: `crates/rdocx-html/src/markdown.rs` (406 lines changed), `crates/rdocx-html/src/lib.rs` (2), `crates/rdocx/tests/regression_test.rs` (283), `crates/rdocx-cli/tests/integration.rs` (51) and `docs/hld/10-bindings-spec.md` (18). `git diff` in the worker hashes to sha256 198eb446...fabfcb, equal to the custody `pass1/F-X330-pass1.diff`. `markdown.rs` hashes to 2630457f, the approved revision 4 prototype. The worker HEAD is e57d313a and its status shows only those 5 files.

**Verdict**: 1 defect, 3 smells, 4 nitpicks

Line numbers below are in the worker tree with the diff applied.

## How this pass ran

Two exports under `/private/tmp/s961-f330-mic1-*`, made by `git archive e57d313a`. The fix export had the custody diff applied with `git apply`, and the predecessor export did not. Each had its own target. Toolchain 1.97.1 with `--locked --offline --jobs 2`, and `RUST_MIN_STACK=8388608` from the custody `env.sh`. A throwaway probe example in each export built a one-paragraph document through `OpcPackage`, the same way the body test does. It wrote the Markdown through `Document::to_markdown` and read it with the pinned pulldown-cmark 0.13.6 under `ENABLE_TABLES | ENABLE_STRIKETHROUGH`. For each case it checked two things. First, which blocks formed, allowed per context: a plain paragraph, a heading, a `Quote` paragraph, a `Quote` heading, a bullet item or a table cell. Second, that the rendered text, with whitespace removed, equals the document text, with whitespace removed. All exports and targets were removed with `rm -r` afterwards.

Recorded results, consumed from runs in this pass:

- New body test, 5 passed with the `fx203_markdown` controls. CLI integration binary, 129 passed. `rdocx-html`, 15, 8 and 1 passed. All on the fix.
- `cargo fmt --all --check` and `cargo clippy -p rdocx-html -p rdocx -p rdocx-cli --all-targets -- -D warnings` reported only the throwaway probe file. They reported nothing in the diff.
- The 7 sample `.md` files were regenerated with `generate_all_samples` on both exports. All 7 are byte-identical between predecessor and fix, and equal to the custody `samples-pred/`.
- Random fuzzing covered 6000 documents per build, over the six contexts. Items were text built from risky tokens, tabs, breaks, page breaks, symbols, comment references, empty and filled complex fields, symbol-in-run and hyperlinks. The predecessor failed 673 and 666 of them. The fix failed 87 and 75. Every remaining fix failure belongs to D1, S2 or the accepted quote-split behaviour described in the design reviews. The fuzz found no remaining failure in plain paragraphs, table cells, references or delimiter rows.
- `escape_markdown_text` was fuzzed over 20000 strings read as a plain paragraph. The predecessor failed 2259, the fix 0.
- Targeted references on the fix were all escaped and rendered as written: `&frac12;`, `&sup2;`, `&#1234567;`, `&#0000060;`, `&#x00003C;`, `&#X3c;`, `&CounterClockwiseContourIntegral;` and the same name split across three runs with a symbol between them. Also `&lt;` in a cell and in a heading split across runs.
- Ordinary prose was checked in all six contexts on both builds. That covered `R&D`, `Q&A`, `Tom & Jerry`, `A | B | C`, `Name:` tab `Value`, `Ratio 1:2 - ok`, `1. Not a list`, `Use the -v flag`, `x = y + z`, `&`, `&&`, `& ;`, `a &b`, multi-line text with a break and a tab, and a two-space lead. The output is unchanged except for the intended cases (a tab or four-space first line, the multi-line quoted heading) and N3.
- The writer's K1 to K20 logs were inspected. Each body run failed at the exact equality, and the left-hand sides show the expected legs moving, for K3, K9, K12, K18 and K20 in particular. `mutants.log` records 20 verified restores to 2630457f.

## Defects

### D1, a marker after a tab or deep indent still opens a block in list items and quotes, a lone CR included
`crates/rdocx-html/src/markdown.rs:511`, with the consumers at `:409-420` (list items), `:314` (quote prefix) and `:381` (heading trim)

`escape_line_start` looks for a block marker only after at most three leading spaces (`:511`, which counts `b' '` only). That is right only for a line written at column 0 of a plain paragraph, where a tab or four spaces always make indentation and a marker after them is inert. The writer puts the escaped text in two other places:

- **Under a prefix that is not a multiple of four columns.** A `Quote` paragraph's lines get `> ` (`:314`). Bullet and ordered item continuation lines get the item's content column, 2 or 3 (`:416-420`). After `> ` or two columns, a tab advances only 2 columns, so a marker after it has 1 to 3 columns of indentation and opens a block.
- **After a trim.** A list item's first line is trimmed (`:409`), and so is a heading (`:381`, `:327`). Leading whitespace that kept a marker inert is removed, and the unescaped marker follows `- ` or `# `.

Observed on the fix, read by pulldown-cmark 0.13.6 with the importer's options. The predecessor writes the same:

| Context and document text | Markdown written | Read as |
|---|---|---|
| Bullet item `a&#13;&#9;# x` (a lone CR) | `- a\r\t# x` | list, item, **heading** `x` |
| Bullet item `a&#10;&#9;- x` | `- a\n  \t- x` | nested **list** |
| Bullet item `a`, `<w:br/>`, tab, `1. x` (also `+ x`, `> x`, `===`) | `- a  \n  \t1. x` | nested **list** (quote, setext **heading**) |
| `Quote` paragraph `a`, `<w:br/>`, tab, `# x` (also `- x`, `1. x`, `+ x`, `> x`) | `> a  \n> \t# x` | quote with p and **heading** (list, nested quote) |
| `Quote` paragraph `a`, `<w:br/>`, tab, `===` | `> a  \n> \t===` | quote with a setext **heading** `a` |
| Bullet item `    + x` | `- + x` | nested **list** |
| Bullet item tab `> x` | `- > x` | **quote** inside the item |
| Heading tab `#` | `# #` | empty heading, the `#` is lost |

Each one drops a document character and forms a heading, list or quote. The first row is the exact promise this story makes in its backlog paragraph and A1/A2: "a lone CR can no longer start a heading or list". The body test's own doc comment promises no heading or list "on any such line" (`crates/rdocx/tests/regression_test.rs:404139-404145`), and the new HLD sentence promises a block marker is escaped "after each" line ending (`docs/hld/10-bindings-spec.md:5259-5261`). The defect is older than this story, but it is the story's invariant failing on a shape the plan did not consider, so it is a defect here and not a separate issue. Pass 4's probe covered page breaks and hyperlinks in items. It did not try a tab before a marker on a continuation line or a first line.

The plain-paragraph context is correct, because there a tab really is four columns. A repair that matches the rest of the design is to escape the marker after any run of leading spaces and tabs when the line does not open a block, with no three-space cap. A backslash before ASCII punctuation renders as that punctuation, so lines where the marker was already inert render the same. The first line of a list item or heading, which is trimmed later, needs the same treatment. Discriminating legs are a bullet item and a `Quote` paragraph with CR, LF and `<w:br/>` before a tab and `#`, `-` or `1.`, and a bullet item and heading whose first line starts with a tab or four spaces before `+`, `>` or `#`.

## Smells

### S1, new work per segment and per `&` grows with the paragraph, so large crafted paragraphs go quadratic
`crates/rdocx-html/src/markdown.rs:574`, `:901`, `:1067-1071`, `:1095`

`reference_ahead` itself is bounded. It stops after 32 characters, and a run can only be scanned past about 31 later `&` runs, so the brief's "thousands of runs and many `&`" shapes stay linear. With 5000 runs of `&a `, the time was 0.336 s on the predecessor and 0.350 s on the fix. With 5000 `&` runs each followed by a symbol run, it was 0.658 s and 0.681 s. The quadratic costs are elsewhere:

- `escape_open_indent` runs `out.rfind(['\r', '\n'])` over the whole paragraph written so far, once per link or page-break segment (`:574`). A one-line paragraph of `a & b ` and a hyperlink, repeated, took 0.63 s against 7.30 s at 2000 links, and 1.35 s against 29.96 s at 4000 links, on a debug build. Doubling the size quadruples the time, so the cost is quadratic.
- `push_escaped_text` builds `format!("{rest}{following}")` for every `&` once `following` is non-empty (`:901`). That copies the whole rest of the text each time. A single 400000-character `w:t` of `& ` followed by one more run took 0.91 s against 2.30 s, and the growth is superlinear. The field display arm does the same with `format!("{}{ahead}", ..)` (`:1095`). For each display segment holding `&`, it also concatenates every later segment (`:1067-1071`).

The predecessor does no such per-segment or per-character scan. A converter that takes untrusted DOCX, as the CLI and the bindings do, can be made slow by one large paragraph. The repairs are local. Track where the current line starts instead of searching `out`. Pass `starts_reference` a slice that is cut at `REFERENCE_REACH` characters before it is joined to `following`. Cut the field's later segments the same way. Each keeps the output byte-identical.

### S2, the new HLD sentence promises more than the writer does
`docs/hld/10-bindings-spec.md:5257-5269`, with `crates/rdocx-html/src/markdown.rs:381`, `:409` and `:1521`

The sentence says Word Markdown "writes document text so that a reader shows it as written" and that "Headings and table cells write every line ending as `<br>`". Probes on the fix contradict both, besides D1:

- A heading that ends in ` #` loses it. `Issue #` gives `# Issue #`, which reads as the heading `Issue`. `C #` and a quoted heading `Title ##` behave the same, because CommonMark reads a trailing space and `#` run as the closing sequence (`:381`, also `:299` and `:327`). This is older than the story.
- A list item that starts with a page break is written `- ---` (`:409`), which reads as a thematic break, and the item and its list are lost. Most list-context fuzz failures on both builds have this shape. This is also older than the story, and the marker involved is the writer's own.
- Chart table cells and chart titles drop a lone CR instead of writing `<br>` (`:1521`). The sentence sits in "Word chart text export", so a reader will take "table cells" to include chart tables. The design's Omitted axes records the CR strip, but the HLD does not.

Either narrow the sentence to the five rules it lists, with body tables named and the chart path excepted, or file an F-ID for the trailing heading `#` and the leading page break and say so in the sentence.

### S3, nine mutants survive the full gate, and four of them change rendered text
`crates/rdocx/tests/regression_test.rs:404147`, `crates/rdocx-html/src/markdown.rs:595-607`, `:630`

Each mutant was applied with `sed` to the fix's `markdown.rs` and run against the new body test with the `fx203_markdown` controls, the `markdown_` CLI tests, all of `rdocx-html` and `rdocx --lib -- markdown fx217 roundtrip fx281_chart`. Every log shows `Compiling rdocx-html`. All passed, and the file was restored to 2630457f afterwards.

| Mutant | Change | Rendered effect if shipped |
|---|---|---|
| M1 | decimal limit 7 to 6 (`:598`) | `&#0000060;` reads as `<` and `&#1234567;` as U+FFFD |
| M10 | hex limit 6 to 5 (`:596`) | `&#x00003C;` reads as `<` |
| M2 | drop the `#X` arm (`:595`) | `&#X41;` reads as `A` |
| M3 | entity names letters only (`:601`) | `&frac12;` reads as `½`, `&sup2;` as `²` |
| M4 | `REFERENCE_REACH` 32 to 6 (`:607`) | a long entity name split across runs, such as `&Counter` and `ClockwiseContourIntegral;`, is decoded |
| M6 | drop `.replace("\r\n", "<br>")` in `one_line` (`:630`) | a CRLF in a heading or cell gives two `<br>`, an extra line |
| M5 | treat CRLF as two endings (`:487`) | indentation after a CRLF continuation is over-escaped, whitespace only |
| M7 | list items open a block (`:241`) | a list item's leading tab becomes `&#9;`, whitespace only |
| M8, M9 | cells open a block, chart titles do not (`:1496`, `:1524`) | whitespace only |

M1, M10, M2, M3, M4 and M6 each let a document character or line ending render differently, and the plan's C15 to C17 claim the reference trigger is covered. The REFS leg uses only `&#60;`, `&#62;`, `&lt;`, `&gt;`, `&#x3C;` and `&copy;`, and the split legs use only `lt;`. Adding `&#X41;`, `&frac12;`, `&#0000060;`, `&#x00003C;`, a 31-letter name split across runs, and a CRLF in a heading and a cell would kill all six. M5, M7, M8 and M9 change only whitespace and are recorded for completeness. K1 to K20 are discriminating as recorded.

## Nitpicks

- `docs/hld/10-bindings-spec.md:5261-5262`, "escapes the first character of a line" is the first non-whitespace character. `    :-|-:` is written `    \:-|-:`.
- `docs/hld/10-bindings-spec.md:4679-4682`, the added sentence repeats the one before it ("Markdown escapes the story text and part names with the body writer's escaping"). It also leaves a short line, `A story part that cannot be read leaves`, in the reflowed paragraph.
- `crates/rdocx-html/src/markdown.rs:590-603`, as approved, the superset trigger escapes non-entities that end in `;`. Ordinary `AT&T;` becomes `AT\&T;` and `Fish &chips;` becomes `Fish \&chips;` in every context. Both render the same. This is the only change to ordinary prose seen in this pass.
- `crates/rdocx-html/src/markdown.rs:506-509`, the mirror of D1. A `Quote` paragraph's leading tab is written `> &#9;...`, but after `> ` the tab reaches only 2 columns and was never code. The rendered text gains a leading tab character and is otherwise the same.

## Not found

- **correctness**, outside D1 and S2: line endings (CR, CRLF, LF), delimiter rows (pipe, colon, full, spaced, indented, tab-led, CR, CRLF and LF separated), indented code in paragraphs, after blank lines, after page breaks and before hyperlinks, and references across runs, empty fields, comment references, symbols, field results in both directions and link destinations. None forms a block or decodes a reference on the fix. pulldown-cmark's `scan_table_head` needs a pipe and a hyphen and allows only spaces inside the row, so the writer's rule is a superset. Its `scan_entity` uses 7 decimal and 6 hex digits, with `x` and `X`, and alphanumeric names, which `starts_reference` matches.
- **contract**: the product equals the approved prototype by hash. The A9 expectation is the only moved control. The CLI `concat!` removal leaves the same string literal, because the line continuation strips the next line's leading whitespace. The test diffs equal the custody prototypes apart from that and the `#[test]` hunk anchoring. Both HLD 10 sentences are where the plan places them. Their accuracy is S2 and the nitpicks.
- **panics**: every new slice (`line[1..]`, `replace_range(start..start + 1)`, `url[index + 1..]`, `text[at + 1..]`) starts at an ASCII byte proven by the guard before it. No `unwrap` or `expect` was added.
- **ooxml**: not applicable, no XML is read or written.
- **tests**: K1 to K20 are discriminating. The gaps are S3.
- **structure**: no new trait, module, file or feature. `reference_ahead` takes `impl Iterator` with two instantiations today. `Cow` avoids allocation for borrowed items.
- **shared consumers**: body, Python and WASM call `Document::to_markdown` unchanged. CLI stories trim each text before `escape_markdown_text` (`crates/rdocx-cli/src/commands.rs:398-400`), so the story's `opens` choice matters only for part names. The 7 samples are byte-identical.
