# F-X324, microscope, pass 1

**Reviewed**: the uncommitted `--working` diff of
`/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x324-claude` on
`work/f-x324-claude` over claim Base 477c34d3. 8 files, 166 insertions and 6
deletions: `Cargo.lock` (+1), `crates/rdocx-cli/Cargo.toml` (+1),
`crates/rdocx-cli/README.md` (+3 -1), `crates/rdocx-cli/src/commands.rs` (+7
-2), `crates/rdocx-cli/tests/integration.rs` (+134 -1),
`crates/rdocx-html/src/lib.rs` (+2), `crates/rdocx-html/src/markdown.rs` (+14),
`docs/hld/10-bindings-spec.md` (+4 -2). `git diff | shasum -a 256` is
e96bd0f8baf92aebbe399ed321c7fee51b5db0442649a5242eacd43b4fcd50b9, equal to the
custody `files/F-X324-worker.diff`.
**Contract**: `.claude/plans/F-X324-design.md` revision 3, approved at
4b5033e4, and design contract passes 1 to 3.
**Verdict**: 0 defects, 1 smell, 3 nitpicks

## How it was checked

- Own exports under `/private/tmp/s961-f324-mic1-src` (Base archive plus the
  custody diff, every changed file `cmp`-equal to the worker tree) and
  `/private/tmp/s961-f324-mic1-base` (Base archive), own targets, toolchain
  1.97.1, `--locked --offline --jobs 2`.
- Fixed source, `cargo test -p rdocx-cli --test integration`: 128 passed.
- A hostile DOCX of 45 paragraphs, the same paragraphs in the body and in a
  header, converted with the Base and the fixed CLI. Rendered with
  pulldown-cmark 0.13.6 (the workspace lock pin, `Options::empty()` and
  `Options::all()`) and pandoc 3.11 (`gfm`, `commonmark_x`, `markdown`).
- Seven hostile part names through the story label, rendered the same way.
- Writer mutants N1 to N6 rerun from the custody files, each file sha256
  checked against `mutants-sha256.txt` and each diff checked against its file.
  Five more mutants, N7 to N11, written and run by this review.

## Defects

None.

## Smells

### S1, the gate does not pin trim before escape, and a reordered loop reintroduces block injection
`crates/rdocx-cli/src/commands.rs:398-400`,
`crates/rdocx-cli/tests/integration.rs:813-846`

The fixed loop trims each story text and then escapes it, which is correct.
`escape_block_starts` (`crates/rdocx-html/src/markdown.rs:459-484`) escapes a
block marker only after at most three leading spaces, so the order matters. A
paragraph `    # four space heading` (`w:t` with `xml:space="preserve"`) is
escaped as `\# four space heading` by the fixed code. Mutant N11 escapes first
and trims afterwards:

```rust
for text in texts.iter().map(|text| rdocx_html::escape_markdown_text(text)) {
    let text = text.trim();
```

The escaper sees four spaces, leaves the `#` alone, and the trim then moves
it to the start of the line. Under N11 the CLI writes `# four space heading`,
`- five space item` and `> quote` raw, which pulldown-cmark 0.13.6 renders as
`<h1>`, `<ul>` and `<blockquote>`. This is the Markdown block injection
F-X324 exists to stop. N11 passes all three filtered tests, including the new
one, because no fixture line carries leading spaces. Inline HTML stays escaped
under N11 because `push_escaped` does not depend on position. The regression
gate should reject this plausible refactor. One added story paragraph with
four leading spaces and a block marker, beside the `safe` and `# second line`
paragraph at `integration.rs:846`, would do it. It belongs to the story only,
because the body writer keeps the four spaces as an indented code block.

## Nitpicks

- `docs/hld/10-bindings-spec.md:4677`, the inserted sentence leaves the short
  line `views intact. They print one stderr` unreflowed in the paragraph.
- `crates/rdocx-cli/README.md:193-195`, "the body writer's escaping" is an
  internal term in a user-facing README. "escapes them as the document body is
  escaped" would read better for CLI users. It agrees with the HLD sentence and
  the code either way.
- `crates/rdocx-html/src/markdown.rs:700-705`, outside scope and shared with
  the body writer, so not counted against F-X324. Characters the escaper
  leaves alone still change the rendered text without producing markup. An
  entity reference is decoded, so a part named `/word/h&#60;b&#62;.xml` (`&`
  and `#` are legal in an OPC part name) displays as `/word/h<b>.xml`, and a
  story `&lt;img src=x&gt;` displays as `<img src=x>` text. pandoc `gfm`
  turns `$x$` into MathML, `https://...`, `www.` and e-mail text into links,
  and pulldown-cmark with `Options::all()` turns `: definition` into a
  definition list and `^sup^` into `<sup>`. None is script, a raw element or a
  `javascript:` link. F-X330 covers the carriage return and pipe table
  variants only, so these would need their own item if fidelity is wanted.

## Security probe results

Every hostile line below was converted with the fixed CLI and rendered with
all five renderer modes. No raw HTML element, HTML comment, autolink, image or
`javascript:` link appears in any story rendering. The only elements are `p`,
`br`, `hr`, `strong`, `pre` and `code`, plus the extension elements in the
nitpick above. The same file through the Base CLI renders `<!-- comment -->`,
`<a href="javascript:alert(1)">`, `<img src="javascript:alert(1)">` and an
`http://evil.example/` autolink from the story section, so the probe is
discriminating.

| Class | Inputs | Fixed output |
|---|---|---|
| HTML comments | `<!-- comment -->`, inline `a <!-- c --> b` | `\<!--`, text |
| Autolinks | `<http://evil.example/>`, `<javascript:alert(1)>` | `\<` before each, text |
| Bare URLs | `https://`, `www.`, `javascript:alert(1)`, e-mail | Not escaped, see nitpick 3. `javascript:` is never linked |
| Entity references | `&lt;img ...&gt;`, `&#60;script&#62;`, `&#x3C;b&#x3E;`, `&amp;` | Decoded to text, never markup |
| Backslash at end of line | `trailing backslash\`, line break, `next line`, and a lone `\` | `\\`, no hard break |
| Nested emphasis | `***nested _emph_ **strong***`, `__init__` | Every `*` and `_` escaped |
| Unicode lookalikes | Fullwidth `＜` `＞` `＊`, `‹` `›`, `˂` `˃`, `∗` | Unchanged, CommonMark ignores them |
| Leading whitespace | Tab, `w:tab`, three spaces, four spaces after a blank line, NBSP, U+3000 | Escaped after trim, a four-space line after an internal blank line becomes a literal code block |
| Line separators | U+2028, U+0085 | Not line endings in either renderer, no block |
| Very long lines | 20000 `x`, `<` and `*` in one line, 5000 `[` and `]`, 3000 `>`, 3000 backticks | Escaped, the 260 KB file converts without delay |
| Control characters | C0 other than tab, LF and CR cannot appear in XML 1.0 text | CR is F-X330, not counted |
| Part names | `h&lt;img&gt;`, `h%3Cimg%20src=x%3E`, `h'a'(x)`, `h&#60;b&#62;`, `h__x__**y**`, `h~~x~~`, and one with `$`, `!`, `@`, `:`, `,` and `=` | Label stays one `strong` and text, see nitpick 3 for `&` and `$` |

Body against story on the hostile file: each of the 33 paragraphs written as
one text run is byte-equal between the body and the header section. The 12
paragraphs built with `w:br`, `w:cr` or `w:tab` differ only where expected,
a body hard break `  \n` against a story soft break `\n`, and a leading
`w:tab` the body keeps and the story trims.

## Body output unchanged

`crates/rdocx-html/src/markdown.rs` gains 14 lines and loses none. No body
function changes, and `escape_markdown_text` has one caller set,
`crates/rdocx-cli/src/commands.rs:396` and `:400`. Python `to_markdown`
(`crates/rdocx-py/src/document.rs:13705-13706`) and WASM `to_markdown`
(`crates/rdocx-wasm/src/lib.rs:103-104`) reach the body writer through
`Document::to_markdown` only, so their output cannot change. They were not
rebuilt. The seven samples converted by the Base and fixed CLI built here are
byte-identical, and equal to the writer's `samples-md/*.fixed.md`. Their story
texts carry no escapable character, so the samples are a body control and do
not exercise the change. The hostile file's body section is byte-identical
between the Base and fixed CLI.

## Public API and Semver

The only new public path is `rdocx_html::escape_markdown_text`, a
`#[doc(hidden)] pub fn` in the private `markdown` module, re-exported at
`crates/rdocx-html/src/lib.rs:8`. `cargo doc -p rdocx-html --no-deps` lists
no page, sidebar entry or search entry for it. Adding an item is additive.
rdocx-html 0.17.0 is published (`v0.17.0` tag, registry cache), and the
workspace dependency requirement `version = "0.17.0"` (`Cargo.toml:77`) is
bumped with each family release, as at v0.16.3 and v0.16.4, so the next
`rdocx-cli` cannot resolve a `rdocx-html` without the helper. rdocx-html has
no features, so the new direct edge unifies nothing. cargo-semver-checks is not
installed here, so its handling of the hidden item was not observed. The claim
is consistent with the item being hidden and additive.

## Lock deviation

The `Cargo.lock` diff is exactly one added line, `"rdocx-html",` in the
`rdocx-cli` dependency list. `logs/lock-update.log` records the `--locked`
refusal, the one `cargo metadata --offline` update and a passing `--locked`
recheck. Every build here ran with `--locked`.

## Mutants

| Mutant | Change | Result here |
|---|---|---|
| N1 | Part name raw | RED new test (`integration.rs:913`) |
| N2 | Story text raw | RED new test and A5 (`:793`) |
| N3 | Helper without `escape_block_starts` | RED new test |
| N4 | Helper without `push_escaped` | RED new test and A5 |
| N5 | Escape moved into `converted_story_parts` | RED new test HTML (`:924`) and A5 HTML (`:798`) |
| N6 | Escape in both places | RED new test and A5 |
| N7 | Kind label also escaped, `text\_box` | RED `text_views_read_every_story_after_the_body` |
| N8 | Block starts checked on the first line only | RED new test (A2) |
| N9 | `escape_block_starts` before `push_escaped` | RED new test |
| N10 | Helper also escapes `&` | RED new test and A5 |
| N11 | Escape before trim | Survives, S1 |

N1 to N6 match the writer's `logs/run-mutants.log` test by test.
`text_views_read_every_story_after_the_body` stays GREEN under N1 to N6 and
N8 to N11. Every mutated file was restored and `cmp`-checked against the fixed
copy, and the export ended byte-equal to the custody fixed files.

## Docs

The HLD 10 sentence (`docs/hld/10-bindings-spec.md:4674-4676`) and the README
sentence (`crates/rdocx-cli/README.md:193-195`) say the same thing and match
the code. Markdown applies `escape_markdown_text` to the part name and each
story text (`commands.rs:396`, `:400`), and HTML applies `quick_xml` escaping
(`commands.rs:418`, `:422`), unchanged. The kind label is unescaped, as
the plan states. The plan's HLD impact list names only HLD 10, and the README
sentence is the plan's stated outside-HLD addition.

## Not found

- **correctness**: no wrong logic in the helper or the two call sites. The
  composition equals the body path for unformatted single-line text on all 15
  fixture lines and the 45 hostile lines.
- **contract**: the product files do what the plan says and nothing more. A1
  to A7 are covered as the plan maps them.
- **panics**: none. The slice in `escape_block_starts` splits at an ASCII
  byte count, always a character boundary. No `unwrap` or indexing was added
  to product code.
- **ooxml**: not applicable, no XML parser or serializer changed.
- **tests**: apart from S1, the new test's whole-file equality rejects every
  other mutant tried, and the predecessor RED at `integration.rs:913` shows the
  raw label and raw story text.
- **structure**: one composed function, no trait, generic, wrapper, flag,
  module or file. The new crate edge was approved as Q-F324-2.
- **public API**: one hidden item, no Python, WASM or facade change.
