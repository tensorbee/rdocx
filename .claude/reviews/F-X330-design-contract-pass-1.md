# F-X330, design contract, pass 1

**Reviewed**: `F-X330-design.md` draft revision 1 (sha256 d99f9fa643a302cd295003302d8ba87f2dbe835d2ba70d9429120ec01b191903, 242 lines). Also reviewed: the prototype `f330/proto/f330-fix.diff` (26b692f2, giving `markdown.rs` 78003f75), the planned body test (`f330/proto/f330-body-test.diff`, 283b50ad), the CLI test, mutants K1 to K7, and the logs and sample outputs under `f330/`. Every hash in `f330/logs/artifact-sha256.txt` verified. Source read at canonical `sprint/s96.1` d4bf89dd.
**Reviewer**: independent design contract reviewer, not the drafter
**Verdict**: 1 defect, 0 smells, 2 nitpicks

## Pin check

The draft pins 5966c8a2. `git diff --stat 5966c8a2 d4bf89dd` touches no crate, `Cargo.*` or script file, so every cited source line holds. The predecessor for this story is 5966c8a2 with the F-X324 prototype on top. `f330/proto/markdown.f324.rs` (e9cfebf4) is the d4bf89dd `markdown.rs` (34104fe2) plus F-X324's helper, and nothing else.

## Independent evidence

Every run below used a `git archive` export of d4bf89dd at `/private/tmp/s961-f324-330-cp-export`, with its own target `/private/tmp/s961-f324-330-cp-target`. The setup was toolchain 1.97.1, `--locked --offline --jobs 2`, `RUST_MIN_STACK=8388608`, and the oracle bin first on PATH. The F-X324 `lib.rs` was layered on, and `markdown.rs` was switched between `markdown.f324.rs` (predecessor) and `markdown.f330.rs` (fix), each checked by sha256.

- **The drafter's body test, compiled unchanged in a standalone test binary**: RED on the predecessor (the exact equality fails) and GREEN on the fix.
- **My own probe**: each case is one paragraph, heading or table cell, written through `Document::to_markdown` and read with the pinned pulldown-cmark 0.13.6 under the importer's options `ENABLE_TABLES | ENABLE_STRIKETHROUGH`. The results:

| Case | Predecessor Markdown, blocks | Fix Markdown, blocks |
|---|---|---|
| `a\|b`, `<w:br/>`, `\|-\|-\|` | `a\|b  \n\|-\|-\|`, TABLE | `a\|b  \n\\\|-\|-\|`, p |
| `safe&#13;# heading&#13;- item` | p, H1, LIST | `safe\r\\# heading\r\\- item`, p |
| `\|a\|`, `<w:br/>`, `\|-\|` (one column) | TABLE | p |
| `Title&#13;   ===` (3 spaces) | H1 | `Title\r   \\===`, p |
| `Title&#13;---`, `Title&#13;   ---` | H2, H2 | p, p |
| `a&#13;1) x` | p, LIST | `a\r1\\) x`, p |
| `\|&#9;-&#9;\|&#9;-&#9;\|` after a pipe row | p | escaped, p |
| Heading `a\|b&#13;\|-\|-\|` | H1, p | `# a\|b<br>\\\|-\|-\|`, H1 |
| `c\|d&#13;     -\|-` (5 spaces) | p | escaped, p |

So RED reproduces with the pinned parser, and the fix holds on every block start, setext underline, delimiter row and heading I could construct. The constructions covered CR, CRLF and LF, delimiter rows with inner tabs, leading spaces, a leading tab, one column and trailing pipes, setext underlines with 0 to 3 spaces after a CR, and ordered `1)` lists. Three shapes are not tables under either version: a delimiter row with no-break spaces, a row with trailing text (`|-|-| x`), and a row ending in a backslash. pandoc 3.11 also reads the no-break-space row as a paragraph.

**Table cells.** For a cell whose text is `|-|-|`, ` | - |` or `x&#13;|-|`, the new rule puts `\` before the leading pipe, and the cell writer then writes `\\|`. Both pulldown-cmark 0.13.6 and pandoc 3.11 render the cell exactly as `|-|-|`, `| - |` and `x<br>|-|`. GFM unescapes `\|` inside a cell before reading inlines, so there is no cell split and no stray backslash. A cell holding `:-|-:` renders `:-|-:`.

## Defects

### D1, Q-F330-3 rests on a false premise, and the code-block class it describes is wider and more common than recorded
`F-X330-design.md:112`, `F-X330-design.md:242`, `crates/rdocx-html/src/markdown.rs:459-484`

The plan says a paragraph break from two raw line endings followed by four spaces makes an indented code block. It says "escaping cannot reach it, because four spaces after a blank line make code whatever character follows", and recommends logging it. Both the premise and the scope are wrong.

**Scope.** CommonMark makes an indented code block from any line that opens a block with four or more columns of leading whitespace. The body writer emits such lines in more places than the plan records. The following were observed on both the predecessor and the fix:

| Document text | Markdown written | pulldown-cmark reads |
|---|---|---|
| a paragraph starting with `<w:tab/>`, then `Tabbed paragraph` | `\tTabbed paragraph` | CODE |
| a paragraph starting with four spaces | `    Spaced paragraph` | CODE |
| `a`, `<w:br/>`, `<w:br/>`, `    code` | `a  \n  \n    code` | p, CODE |
| `a&#13;&#13;    code` | `a\r\r    code` | p, CODE |
| `a&#10; &#10;    code` | `a\n \n    code` | p, CODE |
| `a&#13;&#13;`, `<w:tab/>`, `code` | `a\r\r\tcode` | p, CODE |
| `&#13;    code` | `\r    code` | CODE |

The first row is the common one. A Word paragraph that begins with a tab character is ordinary input, and today its whole text is shown as code in body Markdown, Python and WASM `to_markdown`, and CLI conversion. The third row is two Shift+Enter breaks followed by indentation. It needs no unusual character at all.

**Premise.** A backslash cannot escape a space, but a numeric character reference can stand for it. pulldown-cmark 0.13.6 renders `&#9;Tabbed paragraph` as `<p>\tTabbed paragraph</p>`, and `a\r\r&#32;   code` as `<p>a</p><p>    code</p>`. pandoc 3.11 also reads both as paragraphs. The reference decodes to the same character, so every character of the document text is kept, including in the importer's round trip.

**Ruling.** This is a defect of the class F-X330 exists to fix: document text changes its block structure. It lives in the same function, has the same consumers and needs the same tests. A separate story would rewrite `escape_line_start` again right after this one. Under the user's standing request to fix logged findings in this sprint, fold it into F-X330. That needs one backlog sentence, which the INT records as the answer to Q-F330-3.

**Recommended rule.** In `escape_line_start`, a line opens a block if it is the first line of the text, or if it follows an empty or whitespace-only line. When such a line's leading spaces and tabs reach four columns, with a tab advancing to the next multiple of four, write its first whitespace character as `&#32;` or `&#9;`. Escaping runs before the writer adds quote and list prefixes, so the first line of a quoted paragraph or a list item is covered too.

**What the repair adds to the plan.**
- An acceptance row with the seven legs above.
- A mutant that applies the rule only on the first line, or only after a blank line.
- A mutant that counts spaces but not tabs.
- An update to the samples statement. No sample `.md` block starts with indentation from document text: the one indented line, `feature_showcase.md:99`, is the writer's own nested-list prefix. The implementer still confirms that the samples are unchanged.

A paragraph split by two raw line endings, `a&#13;&#13;b` read as p, p, is not a defect in this ruling. Both texts and their separation survive, and CommonMark has no blank line inside a paragraph. The plan may record that as accepted output.

## Smells

None.

## Nitpicks

- `F-X330-design.md:155`, A5 pins cells with a CR and an LF but no cell holding a delimiter-shaped line. The new rule composes with the cell writer's pipe escape into `\\|`, which is correct only because GFM unescapes `\|` in cells first (see Independent evidence). Add a cell `|-|-|` leg expecting `| \\|-\|-\| |` in the Markdown and one header cell reading `|-|-|`. Then a later change to either escape cannot split the cell unseen.
- `F-X330-design.md:207`, the HLD 10 sentence goes under "CLIs", but the rule is the body writer's, which Python and WASM `to_markdown` also use. The section that defines Word `to_markdown_with_diagnostics` is "Word chart text export" (`docs/hld/10-bindings-spec.md:5241-5247`). Put the sentence there, or in both places, so a reader of the binding contract finds it.

## Rulings on the open questions

### Q-F330-1, `<br>` for raw line endings in headings and cells

Accept. Headings and table rows already write a hard break as `<br>` (`markdown.rs:318`, `:369`, `:1205`), so `one_line` extends an existing policy to the other line endings rather than adding one. Without it, a raw CR breaks the construct. The predecessor reads the heading `a|b&#13;|-|-|` as H1 plus a paragraph, and the fix reads one H1. A table row that spans two lines cannot be a row at all. It is in scope because it is the same defect, document text changing block structure, in the same writer.

### Q-F330-2, keep a lone CR as a line ending, or write `&#13;`

Keep it as a line ending, as prototyped.
- It treats CR exactly as the writer already treats LF.
- One escaping rule then covers all three endings.
- The output stays readable.
- `&#13;` would special-case CR only. LF would still need this story's escaping, and a text could not use `&#10;` without changing every existing LF document.
- `&#13;` would stop two CRs from opening a block, but D1's rule fixes that for CR and LF alike, so it gives no extra protection.

### Q-F330-3, two raw line endings followed by indentation

A defect, and it belongs in F-X330, widened to every block-opening line as D1 rules. The premise that escaping cannot reach it is refuted by the character-reference evidence in D1.

## Other judgements the INT asked for

- **RED reproduces with the pinned pulldown-cmark 0.13.6**: yes, for the drafter's test and for my probe. See Independent evidence.
- **Escape rules complete**: complete for tables, ATX and setext headings, lists, quotes, fences and thematic breaks on CR, CRLF and LF, in paragraphs, headings and cells. Only indented code remains, which is D1.
- **Ordinary text keeps its pipes**: yes. A6 pins `A | B and ratio 1:2 - ok`, `| not a table`, `|-- note --|` and a pipe-less `:-:`. All seven sample `.md` files are byte-identical before and after (`f330/out/samples-pred/`, `samples-fix/`), including the 17 body pipes in `feature_showcase`. The rule touches only lines made entirely of `|`, `-`, `:` and whitespace. K7 shows why escaping every pipe is rejected.

## Not found

- **correctness**: the line-ending loop keeps CRLF as one ending, keeps a trailing ending without inventing a line, and slices only at ASCII boundaries. The delimiter test runs only when the existing rule did not fire, so a `-`-led row keeps its single backslash.
- **contract**: no public signature, module or file changes. `escape_markdown_text` gains the behaviour, as F-X324's helper intended. Dependency readiness correctly requires F-X324 completion before implementation.
- **tests**: K1 to K7 are plausible and each names the leg that kills it. I did not rerun them, and their logs are consistent with the Test matrix.
- **panics**: none introduced.
- **hash harness**: the harness hashes no Markdown, and the sample `.md` files are unchanged.

## Cleanup

The export and target were removed with `rm -r` after the runs.

Verdict: revise
