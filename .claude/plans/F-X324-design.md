# F-X324, Escape story text and part names in CLI Markdown conversion

**Status**: completed
**Sprint**: S96.1
**Size**: S
**Depends on**: none
**Test gate**: regression

Draft revision 3 of 2026-11-13, written under `/design F-X324 --draft`. The user moved this finding into S96.1 under Q-S961-INT-38 (`docs/sprints/CURRENT_SPRINT.md:351-353` at 5966c8a2). It is registered at `docs/hld/14-development-backlog.md:9490-9498`. Every citation is pinned to canonical `sprint/s96.1` at 5966c8a2 unless it names a custody file. `git diff --stat f9618d84 5966c8a2 -- crates Cargo.lock Cargo.toml scripts` is empty, so every source pin and every revision 1 run still applies. Between 8af7366b and 5966c8a2 only tracker and backlog text changed, the registration of F-X330. `DESIGN/` below is the custody directory `~/rdocx-temp-custody-20261112/s961-f324-f327-design-1/`.

Revision 3 answers design contract pass 2 (`DESIGN/F-X324-design-contract-pass-2.md`, 0 defects, 1 smell, 1 nitpick), text only. Revision 2 is kept as `DESIGN/r2/F-X324-design.rev2.md` (sha256 1bd6f7cc).

| Finding | Where answered | How |
|---|---|---|
| S1 | Header, Semver, Dependency readiness, Contract closure, Findings outside scope, Open questions Q-F324-3 | Q-F324-3 is answered by F-X330, registered by the user under Q-S961-INT-40. The pending and follow-up wording is replaced by F-X330, and the header is re-pinned to 5966c8a2 |
| Nitpick | Acceptance criteria, Implementation checklist | The custody test text still has 8 lines. The implementer extends it to the 15 of A1 and runs rustfmt on it |

Revision 2 answered design contract pass 1 (`DESIGN/F-X324-design-contract-pass-1.md`, 0 defects, 1 smell, 4 nitpicks) by finding ID. The INT adopted the reviewer's rulings. Revision 1 is kept as `DESIGN/r2/F-X324-design.rev1.md` (sha256 fdba60f5). No product evidence was rerun.

| Finding | Where answered | How |
|---|---|---|
| S1 | Findings outside scope, Open questions Q-F324-3 | The pipe table and its two variants, a colon-led delimiter row and a lone carriage return, are one referenced finding outside F-X324, with the INT's F-ID question pending. F-X324 keeps body Markdown unchanged |
| Nitpick 1 | Acceptance criteria fixture, A1 | `LINES` carries all 15 probed lines |
| Nitpick 2 | Test matrix C1, Test plan | The double-escape trap is mutant N6 |
| Nitpick 3 | Rejected alternatives | Story assembly inside `rdocx-html`, and `HtmlInput` through `rdocx_html::to_markdown` |
| Nitpick 4 | Header, Dependency readiness | The intake citation is `CURRENT_SPRINT.md:346-348` |
| Q-F324-1, Q-F324-2 | Open questions | Approved by the INT, option A and the new edge |

## Problem

`push_markdown_stories` (`crates/rdocx-cli/src/commands.rs:375-400`, from F-X143 at 7b0bba93 and F-X203) appends each related story part after the converted body. It writes the part name into the label with `format!("**{}** ({part_name})\n\n", ...)` and each story text with `markdown.push_str(text)`, both raw. The body writer in `rdocx-html` escapes the same kind of text in two steps. `push_escaped` (`crates/rdocx-html/src/markdown.rs:684-692`) puts a backslash before `\`, `` ` ``, `*`, `_`, `[`, `]`, `<` and `~`, and `escape_block_starts` (`markdown.rs:459-484`) escapes a `#`, `>`, `+`, `-`, `=` or an ordered-list number at the start of every line. The HTML sibling `push_html_stories` (`commands.rs:402-427`) escapes the same part name and text with `quick_xml::escape::escape` (`commands.rs:413`, `:417`). So a header, footer, note or text box can put raw Markdown or inline HTML into the converted file, and a renderer that passes HTML through can run it.

Predecessor evidence (`DESIGN/logs/f324-base-probe.log`, `DESIGN/probe-out/base-stories.md`). A header and a footer each carry the paragraphs `*bold*`, `[link](x)`, `<img src=x onerror=alert(1)>`, `# heading`, `- item`, `` `code` ``, `1. one`, `> quote`, `~~strike~~`, `_under_`, `back\slash`, `![img](x)`, `+ plus`, `===`, an ordinary sentence, and one paragraph `safe`, `<w:br/>`, `# second line`. The body carries the same first fifteen paragraphs. The body section comes out escaped, `\*bold\*`, `\<img src=x onerror=alert(1)>`, `\# heading` and so on. Both story sections come out raw. Rendered with pandoc 3.11 (`-f gfm -t html`, unpinned, design evidence only, `DESIGN/probe-out/base-stories.pandoc.html`), the story sections contain a raw `<img src=x onerror=alert(1)>` element, `<em>`, `<a href="x">`, `<h1>`, `<ul>`, `<ol>`, `<code>`, `<blockquote>`, `<del>` and an `<img src="x">`, 26 markup lines in all, and the soft line break lets `# second line` become a second `<h1>`. A header part renamed `/word/h*e*a_d_~~er~~+(x).xml`, which OPC admits (`*`, `+`, `(`, `)` are sub-delims and `_`, `~` are unreserved), renders its label as `/word/h<em>e</em>a_d_<del>er</del>+(x).xml`.

## Spec reference

- `docs/hld/10-bindings-spec.md`, "CLIs", the `convert` paragraph at lines 4673-4678: "`convert` to Markdown or HTML appends the same parts after the body under a bold label, and leaves comments out as review annotations."
- `docs/hld/10-bindings-spec.md`, "Native Word facade stability", line 3: "Body Markdown remains separate from related-story text." Python and WASM `to_markdown` write the body only, so the CLI is the only writer of related-story Markdown.
- `docs/hld/03-architecture.md`, "The dependency rule" and the crate list at line 510, `rdocx-html` as the "outbound HTML and Markdown emitter".
- `docs/hld/15-build-and-toolchain.md`, "Publishing", line 557, the publication order `rdocx-html -> rdocx -> rdocx-cli`.

## Approach

### The choice

Reuse the body writer's two escaping steps for story text and part names by exposing one composed function from `rdocx-html`, and call it from `push_markdown_stories`. No second escaper is written. The CLI does not depend on `rdocx-html` directly today (`crates/rdocx-cli/Cargo.toml:42-51`), but `rdocx` already depends on it unconditionally (`crates/rdocx/Cargo.toml:46`), so the CLI compiles no new crate. The new direct edge is one manifest line and one `Cargo.lock` line.

### The product change

`crates/rdocx-html/src/markdown.rs`, after `escape_block_starts`:

```rust
/// Escape plain text as the body writer escapes document text: each character
/// that would start emphasis, a code span, a link, raw HTML or strikethrough,
/// then a block marker at the start of any line. For callers in this
/// workspace that write other text beside a converted body, not a stable
/// interface.
#[doc(hidden)]
pub fn escape_markdown_text(text: &str) -> String {
    let mut escaped = String::with_capacity(text.len());
    for character in text.chars() {
        push_escaped(&mut escaped, character);
    }
    escape_block_starts(&escaped)
}
```

`crates/rdocx-html/src/lib.rs`, after the private module list (`lib.rs:3-6`): `pub use markdown::escape_markdown_text;`.

`crates/rdocx-cli/Cargo.toml`, `[dependencies]`: `rdocx-html = { workspace = true }` after `rdocx-oxml`. `Cargo.lock` gains exactly `"rdocx-html",` in the `rdocx-cli` dependency list (`Cargo.lock:1537` package, prototype diff `DESIGN/proto/f324-Cargo.lock.diff`). A `--locked` build refuses until the lock is updated (`DESIGN/logs/f324-locked-check.log`), so the lock line is part of the change.

`crates/rdocx-cli/src/commands.rs`, `push_markdown_stories`: the label becomes `format!("**{}** ({})\n\n", story_kind_name(kind), rdocx_html::escape_markdown_text(part_name))` and each trimmed nonempty text is pushed as `rdocx_html::escape_markdown_text(text)`. The doc comment adds "Story text and part names are escaped as the body writer escapes its text." The whole prototype is `DESIGN/proto/f324-fix.diff` (sha256 fdf3f552), every artifact hash is in `DESIGN/logs/artifact-sha256.txt`.

### Why this composition equals the body writer

For unformatted text the body path is `collect_run_pieces` (`markdown.rs:694`) calling `push_escaped` per character (`markdown.rs:746`), then `render_inline`, which for one unmarked piece only splits and rejoins whitespace (`markdown.rs:859-893`), then `escape_block_starts` in `push_inline_segment` (`markdown.rs:631-632`). `emit_chart_table` already composes the same two steps for chart titles (`markdown.rs:1220-1233`). The prototype shows the story blocks equal the body blocks for all fifteen shared paragraphs in both the header and the footer (`DESIGN/logs/f324-proto-probe.log`, `agreement header ... equal true`, `agreement footer ... equal true`), and the body section is byte-identical before and after.

### What is deliberately not escaped

- The story kind label (`story_kind_name`, `commands.rs:351-364`) is a fixed ASCII constant such as `text_box`, written inside `**...**`. An intraword `_` is not emphasis, so escaping it would only change the label.
- `&` and `|` are not escaped, exactly as in the body writer. An entity reference renders as text, never as markup. A pipe can still form a GFM table in story text and in the body alike, see Findings outside scope.
- Plain `text`, `text --json` and HTML conversion read the same `StoryText` items and keep their raw text. The escape is applied only where Markdown is written, not in `story_parts` or `converted_story_parts`, which HTML shares.

### Semver

`rdocx-html` (published in the seven-package family at 0.17.0) gains one item, `rdocx_html::escape_markdown_text(text: &str) -> String`, marked `#[doc(hidden)]`. Adding an item is additive, a patch-level change under Cargo's 0.y rules, and cargo-semver-checks 0.51.0, the pinned release tool, does not treat a hidden item as public API. Hidden, approved as Q-F324-1, because its only consumer is the workspace CLI, and the body writer's escaping set may change with the body writer, as F-X330 will. `rdocx-cli` has no library API. Its Markdown output changes for story text and part names that contain an escapable character, a patch-level security fix. No Python, WASM or `rdocx` facade signature changes.

## Consumer map

| Rule | Entry points and outputs | Shared provider and caller policy | Lifecycle stages compared |
|---|---|---|---|
| Story text and part names in converted Markdown are escaped as body text is | `rdocx convert --to md` and `--to markdown`, `commands.rs:904-913` to `push_markdown_stories` | `rdocx_html::escape_markdown_text`, composed from the body writer's `push_escaped` and `escape_block_starts`. The CLI owns where it is applied | Body section against each story section on one input, before and after |
| HTML conversion escapes for HTML only | `convert --to html`, `push_html_stories` | `quick_xml::escape::escape`, unchanged | Same input, HTML output unchanged |
| Text views keep raw story text | `rdocx text`, `text --json` | `story_parts`, unchanged | Same input, raw text printed |
| Body Markdown unchanged | `Document::to_markdown_with_diagnostics`, Python and WASM `to_markdown` | `rdocx-html` body writer, untouched | Body section byte-identical, samples identical |
| Excluded | Python, WASM, `rpptx-cli` | No related-story Markdown writer (`grep -rn "converted_story_parts\|push_markdown_stories" crates` finds only `commands.rs`) | Inventory only |

## Behavior contracts and evidence

| Surface or placement | Exact behavior and boundary examples | Primary source identity and location | Local discriminator or pending evidence |
|---|---|---|---|
| `#[doc(hidden)] pub fn escape_markdown_text(text: &str) -> String` in `rdocx-html`, re-exported at the crate root | Each of `\ ` * _ [ ] < ~` gains a leading backslash. Then on every line, after at most three spaces, a leading `#`, `>`, `+`, `-`, `=` or a 1 to 9 digit number followed by `.` or `)` gains a backslash before it. `""` returns `""`. Text without those characters is returned unchanged. `"*bold*"` gives `\*bold\*`, `"1. one"` gives `1\. one`, `"safe\n# second line"` gives `safe\n\# second line` | `markdown.rs:459-484`, `:684-692` at f9618d84 | A1, A2, A6 |
| Story label `**<kind>** (<part name>)` | Kind unchanged, part name escaped. `/word/header1.xml` unchanged. `/word/h*e*a_d_~~er~~+(x).xml` gives `/word/h\*e\*a\_d\_\~\~er\~\~+(x).xml` | `commands.rs:392` | A3, A4 |
| Story text blocks | Each trimmed nonempty item escaped, then `\n\n`. Empty items still skipped | `commands.rs:393-398` | A1, A2, A5 |

## Dependency readiness

The backlog declares `**Depends on**: none` (`docs/hld/14-development-backlog.md:9494`). `docs/sprints/BACKLOG.md:906` and `docs/sprints/CURRENT_SPRINT.md:63` read `pending`. No in-sprint story edits `push_markdown_stories`, `rdocx-html/src/markdown.rs` or the CLI manifest at 5966c8a2, apart from F-X330 below. That includes F-X320 (story editor in `crates/rdocx/src/document.rs`), F-X328 (rpptx tests) and F-X329 (`crates/rdocx/src/template.rs`), registered at 8af7366b. F-X330, "Escape carriage returns and table delimiter rows in Markdown conversion" (`docs/hld/14-development-backlog.md:9550-9557`, intake `docs/sprints/CURRENT_SPRINT.md:343-345`), depends on F-X324 and is its one named dependent. It edits `escape_block_starts` after F-X324, and stories inherit the change through `escape_markdown_text`. No A1 line starts with `|` or `:` or carries a `\r`, so neither story's expectations move. The intake section (`CURRENT_SPRINT.md:348`) requires this story to land before the F-X321 claim, so the F-X321 README archive re-record covers the `crates/rdocx-cli/README.md` sentence below. Re-pin at the claim Base by content: `push_markdown_stories` still pushes `part_name` and `text` raw, `push_escaped` and `escape_block_starts` still have the bodies above, and `rdocx-cli` still has no `rdocx-html` dependency.

## Acceptance criteria

Fixture: `fixture_document(&LINES)` with `LINES` the fifteen probed paragraphs `*bold*`, `[link](x)`, `<img src=x onerror=alert(1)>`, `# heading`, `- item`, `` `code` ``, `1. one`, `> quote`, `~~strike~~`, `_under_`, `back\slash`, `![img](x)`, `+ plus`, `===` and an ordinary sentence `Plain text, with commas. And (parens) & ampersand 100% fine!`. Together they reach every character `push_escaped` escapes (`markdown.rs:687`) and every block marker `escape_block_starts` escapes (`markdown.rs:464`). `set_header` and `set_footer` seed the two parts, whose seed paragraph is replaced by the same fifteen paragraphs plus `safe`, `<w:br/>`, `# second line`. The header part is renamed `/word/h*e*a_d_~~er~~+(x).xml` with its content type override and relationship target moved. Converted with `convert --to md` and `convert --to html`, and read with `text`.

| ID | Input or setup | Expected observation or refusal | Consumers | Local test | Final gate or pending evidence |
|---|---|---|---|---|---|
| A1 | Fixture, Markdown | The whole file equals `{body}\n\n---\n\n**header** (<escaped name>)\n\n{story}\n\n**footer** (/word/footer1.xml)\n\n{story}\n\n`, where `{body}` is the fifteen escaped lines `\*bold\*`, `\[link\](x)`, `\<img src=x onerror=alert(1)>`, `\# heading`, `\- item`, `` \`code\` ``, `1\. one`, `\> quote`, `\~\~strike\~\~`, `\_under\_`, `back\\slash`, `!\[img\](x)`, `\+ plus`, `\===` and the unchanged sentence, joined by blank lines, and `{story}` is `{body}` followed by `safe\n\# second line`. So each story block equals the body writer's block for the same paragraph | `convert --to md` | `markdown_conversion_escapes_story_text_and_part_names_as_the_body_does` in `crates/rdocx-cli/tests/integration.rs` | none |
| A2 | Fixture, the break paragraph | `safe\n\# second line`, each line escaped | Same | Same test | none |
| A3 | Fixture, renamed header | Label `**header** (/word/h\*e\*a\_d\_\~\~er\~\~+(x).xml)` | Same | Same test | none |
| A4 | Ordinary part names and text | Unchanged. `text_views_read_every_story_after_the_body` (`integration.rs:589-711`) passes unmodified, and the ordinary sentence in A1 is byte-equal to its source | `convert --to md` | Existing test plus A1 | none |
| A5 | Existing `Head <b> & co` header | Markdown becomes `Head \<b> & co`. HTML stays `Head &lt;b&gt; &amp; co` | `convert --to md`, `--to html` | `text_views_read_comments_but_conversions_leave_them_out`, expectation at `integration.rs:795` updated, the only existing expectation that moves | none |
| A6 | Fixture, HTML and plain text | HTML contains `<p><strong>header</strong> (/word/h*e*a_d_~~er~~+(x).xml)</p>\n<p>*bold*</p>\n<p>[link](x)</p>\n<p>&lt;img src=x onerror=alert(1)&gt;</p>\n<p># heading</p>`. `text` prints `*bold*`, `[link](x)`, `<img src=x onerror=alert(1)>`, `# heading`, `- item` raw after the header label | `convert --to html`, `text` | Same new test | none |
| A7 | Seven harness samples | Converted Markdown byte-identical before and after, body Markdown unchanged | Body writer, CLI | Design evidence `DESIGN/probe-out/samples-md/` | Hash harness at final gate |

The fifteen escaped values are the design probe's observed body and story output, with story and body equal on all fifteen in both the header and the footer (`DESIGN/logs/f324-proto-probe.log`, `DESIGN/probe-out/proto-stories.md`). The planned test text in `DESIGN/proto/f324-test.fmt.diff` still carries only the first eight and the ordinary sentence. The implementer extends `LINES` and the expected list to the fifteen above, then runs rustfmt on the extended test.

Predecessor RED: A1, A2 and A3 fail at the single Markdown equality on f9618d84, whose source equals 8af7366b, with only the new test added (`DESIGN/logs/f324-base-planned-full.log`, 127 passed, 1 failed, the new test). A4, A5 on the predecessor expectation, A6 and A7 are controls that pass on both, except that A5's updated expectation is RED on the predecessor by construction. Fixed GREEN: `DESIGN/logs/f324-proto-planned-full.log`, 128 passed.

Backlog promises: story text and part names are escaped (A1 to A3), by reusing the body writer's escaping without a second escaper (Approach, A1's body agreement), predecessor RED and fixed GREEN (above), independent review and its own labelled commit (checklist), harness unchanged with the sample check the backlog asks for (Hash harness).

## Test matrix

| Case | Modes or state combined | Expected difference or agreement | Wrong implementation rejected |
|---|---|---|---|
| C1 | Inline punctuation and block starts, header and footer | Story blocks equal body blocks | N3, the helper without `escape_block_starts`, leaves `# heading`, `- item`, `1. one` raw (observed RED in the new test). N4, the helper without `push_escaped`, leaves `*bold*`, `<img ...>` raw (observed RED in the new test and in A5). N6, escaping twice, in `converted_story_parts` and again in `push_markdown_stories`, gives `\\\*bold\\\*`. Composing `escape_block_starts` before `push_escaped` is the same class and gives `\\# heading`. A1's exact equality rejects both by construction, to be observed at implementation |
| C2 | Hostile part name against ordinary part name | Hostile escaped, ordinary unchanged | N1, part name left raw (observed RED only in the new test, A3) |
| C3 | Story text against part name | Both escaped | N2, text left raw (observed RED in the new test and A5) |
| C4 | Markdown against HTML against plain text on one input | Markdown escaped, HTML and text raw | N5, escaping inside the shared `converted_story_parts` so HTML double-escapes (observed RED at the HTML assertion of the new test and in A5's HTML assertion) |
| C5 | One paragraph with a line break | Each line escaped | A per-text rather than per-line block-start check |
| C6 | Ordinary text, every existing story test | Unchanged | Over-escaping such as `&`, `(`, `.` or the kind label |

Omitted axes: notes and text boxes take the same `push_markdown_stories` loop as headers and footers, and `text_views_read_every_story_after_the_body` covers their ordering. Comments are left out of conversions before escaping. A part that cannot be read leaves the stories out before escaping (`text_views_keep_the_body_when_a_story_part_cannot_be_read`).

## Rejected alternatives

- A private escaper in the CLI. The backlog forbids a second escaper, and it would drift from the body writer.
- Documented `pub` in `rdocx-html`. It promises a stable contract for a helper with one workspace consumer (Q-F324-1).
- Re-export through the `rdocx` facade. It adds surface to the main published facade for a CLI-only need.
- Build a throwaway `Document` from the story texts and run the body writer on it. No new API, but it costs a document per conversion, turns a story line break into a hard break and couples the output to `Document::new` styles.
- Make `push_escaped` and `escape_block_starts` themselves public. Two items where one composed rule is wanted, and every caller would have to repeat the order.
- Move the story assembly into `rdocx-html`. It needs the same new edge and publishes a wider, CLI-shaped signature carrying the CLI's label layout.
- Build an `rdocx_html::HtmlInput` from the story texts and call the public `rdocx_html::to_markdown` (`crates/rdocx-html/src/lib.rs:126`). It needs the same new edge plus a synthetic `CT_Document` per conversion.

## Test plan

| Timing | Category | Test | Asserts |
|---|---|---|---|
| local scoped | regression | New `markdown_conversion_escapes_story_text_and_part_names_as_the_body_does` in `crates/rdocx-cli/tests/integration.rs`, a top-level `#[test]` directly after `text_views_read_comments_but_conversions_leave_them_out` (ends `integration.rs:806`). The rustfmt-clean text, with the A5 expectation, is `DESIGN/proto/f324-test.fmt.diff` (sha256 c8f2d329) | A1, A2, A3, A6 |
| local scoped | regression | Update the expectation at `integration.rs:795` to `Head \\<b> & co` | A5 |
| local scoped | regression | Predecessor: export the claim Base with only the new test added, own `CARGO_TARGET_DIR`, `cargo test --locked --offline -p rdocx-cli --test integration` | RED in the new test only, 127 passed |
| local scoped | regression | Fixed source, same command | 128 passed |
| local scoped | regression | Mutants on the fixed source, each with sha256 and verified restore, filter `markdown_conversion_escapes text_views_read_comments_but_conversions_leave_them_out text_views_read_every_story_after_the_body`. N1 part name raw. N2 text raw. N3 helper without `escape_block_starts`. N4 helper without `push_escaped`. N5 escape moved into `converted_story_parts`. N6 escape applied twice, in `converted_story_parts` and in `push_markdown_stories` | All six RED in the new test, N2, N4 and N5 also in A5, `text_views_read_every_story_after_the_body` GREEN under all six. N1 to N5 observed on the prototype (`DESIGN/logs/f324-N1.log` to `f324-N5.log`). N6 is rejected by A1's exact equality by construction and is first run at implementation |
| local scoped | risk rider | `cargo fmt --all --check`, `cargo clippy -p rdocx-html -p rdocx-cli --all-targets -- -D warnings`, `cargo test -p rdocx-html`, `python3 scripts/prose_check.py` | Pass. Clippy, rustfmt of the product files and the `rdocx-html` tests (15, 8 and 1 passed) passed on the prototype |
| final sprint | risk rider | `cargo publish --dry-run` for the seven-package family in the sprint union, which now resolves `rdocx-cli -> rdocx-html` | Pass |
| final sprint | risk rider | `/verify --full` with the hash harness | Pass, harness unchanged |

Test gate: regression.

## HLD impact

- `docs/hld/10-bindings-spec.md`, "CLIs", line 4673-4674: after "`convert` to Markdown or HTML appends the same parts after the body under a bold label, and leaves comments out as review annotations." add "Markdown escapes the story text and part names with the body writer's escaping, and HTML escapes them as HTML."
- `docs/hld/14-development-backlog.md`: none.

Outside `docs/hld/`, the implementer adds the same sentence to `crates/rdocx-cli/README.md:191-193`, which the F-X321 README re-record then covers.

## Risk routing

- **Public API of a published crate** (`rdocx-html`): one hidden additive item, Semver as stated. The sprint union already runs `cargo publish --dry-run` and the `.crate` size assertion.
- **Crate dependency graph**: one new edge `rdocx-cli -> rdocx-html` inside the `rdocx-*` family, already transitive through `rdocx`. No `oxml-*` edge changes. Read `docs/hld/03-architecture.md`, "The dependency rule". Approved by the INT as Q-F324-2.
- **Shared semantic behavior with multiple consumers**: one input compared through Markdown, HTML and plain text (C4).
- Not triggered: no parser or serializer of OOXML, unit, layout, trait, generic, new module or file, flag or binding.

## Hash harness

Unchanged. The harness hashes sample DOCX parts, PNG and PDF (`scripts/hash_harness.py:30-48`) and never runs the CLI Markdown path. The sample stories are short header and footer texts, such as the quote footer `QT-2026-0147 | Page`, (`crates/rdocx/examples/generate_all_samples.rs:123-126`, `:776`, `:1001-1002`, `:1247`, `:1447-1449`, `:1723-1725`, `:1854-1855`) with no character the escaper changes. On the prototype `python3 scripts/hash_harness.py --check` reported 49 entries matching (`DESIGN/logs/proto-hash-harness.log`), and the seven regenerated samples converted to Markdown with the predecessor and prototype CLI binaries are byte-identical (`DESIGN/logs/run-mutants.log`).

## Implementation checklist

- [x] Re-pin the claim Base by content as Dependency readiness states
- [x] Predecessor RED with only the new test added, own target
- [x] Product: the `rdocx-html` function and re-export, the CLI manifest and lock line, the two call sites
- [x] Extend the custody test text from 8 lines to the 15 of A1 and rustfmt it
- [x] Update the A5 expectation, then GREEN on the fixed source
- [x] N1 to N6 with sha256 and verified restore
- [x] fmt, clippy, `rdocx-html` tests, prose check
- [x] HLD 10 sentence and the `crates/rdocx-cli/README.md` sentence
- [x] Independent `/microscope` review
- [x] Labelled behaviour commit `F-X324, escape story text and part names in CLI Markdown conversion`, with `Tests,` and `Harness, unchanged` trailer lines and a body line naming the one moved expectation
- [ ] Final sprint: `cargo publish --dry-run` for the seven-package family and `/verify --full` with the hash harness

## Contract closure

Every promised operation has an entry point and an A-ID: story text escaping (A1, A2), part name escaping (A3), unchanged ordinary output (A4, A7), the one moved existing expectation (A5) and the untouched HTML and text consumers (A6). The single new public item has one signature, stated once in Behavior contracts and repeated only by name. Its kind label exclusion and the `&` and `|` policy are stated once. The shared table and block finding is recorded once, as Q-F324-3, outside this story, and F-X330 repairs it. No cached projection, numeric conversion, XML placement or performance budget is involved. No binding gains a method. The plan stays a draft until an independent contract pass finds it closed and the INT approves it.

## Findings outside scope

Referenced finding, Q-F324-3, answered by F-X330. Converted Markdown text can still form tables and blocks that the document text does not contain. This is a fidelity defect, not script injection, because `<` is always escaped. It is shared by the body writer and, through the reused helper, by stories. Three variants are on record:

- A pipe table. `a|b` followed by a line `|-|-|` renders as a table under pandoc 3.11, in a story paragraph with a soft break and in a body paragraph with a hard break (`"c|d  \n|-|-|"`).
- A colon-led delimiter row. The body writer emits `"c|d  \n:-|-:\n\n"` for `c|d`, `<w:br/>`, `:-|-:`, which renders as an aligned table under pulldown-cmark 0.13.6 and pandoc 3.11. `escape_block_starts` escapes a leading `-` but not a leading `:` or `|` (`markdown.rs:464`).
- A lone carriage return. `<w:t>safe&#13;# heading&#13;- item</w:t>` reaches the body writer as `"safe\r# heading\r- item"`. `escape_block_starts` splits on `\n` only (`markdown.rs:460`), so pulldown-cmark renders `<h1>` and `<ul>`. Story text carries the same character (`crates/rdocx-oxml/src/text.rs:10009`). The chart title writer already strips `\r` (`markdown.rs:1229`).

Evidence is the design contract pass 1 probe on an 8af7366b export (`DESIGN/F-X324-design-contract-pass-1.md`, S1) and `DESIGN/logs/` for the first variant. The repair belongs in `escape_block_starts` or `push_escaped`. It changes Python and WASM `to_markdown` body output and the body Markdown contract, a different consumer set from this story. F-X324 keeps body Markdown unchanged and does not repair it. The user registered the repair as F-X330 under Q-S961-INT-40. It depends on F-X324 and lands before the F-X321 claim. Its fix reaches stories through `escape_markdown_text` without changing any F-X324 expectation.

## Open questions

| ID | Affected F-IDs and A-IDs | Decision and recommendation | Status and answer/source |
|---|---|---|---|
| Q-F324-1 | F-X324, Semver, A1 to A3 | Visibility of `escape_markdown_text`. Option A `#[doc(hidden)] pub`, recommended, one workspace consumer and no stable promise. Option B documented `pub`, a supported `rdocx-html` contract. Option C re-export through `rdocx` | Answered: option A, approved by the INT on 2026-11-13, adopting design contract pass 1 |
| Q-F324-2 | F-X324, Risk routing | Confirm the new direct edge `rdocx-cli -> rdocx-html`, already transitive, one manifest and one lock line. The alternatives are in Rejected alternatives | Answered: approved by the INT on 2026-11-13, adopting design contract pass 1 |
| Q-F324-3 | Not F-X324. F-X330, covering body and story Markdown | Register a separate S96.1 F-ID for the pipe table, colon-led delimiter row and lone carriage return variants, as Findings outside scope records. Recommended by pass 1: yes, depending on F-X324, landing before the F-X321 claim | Answered: registered as F-X330 by the user under Q-S961-INT-40 on 2026-11-13, depending on F-X324 |

## INT approval, 2026-11-13

The claude INT approves the current revision (sha256 6c28c645) after 3 independent design contract passes, the last with 0 defects, 0 smells and 1 nitpick (`.claude/reviews/F-X324-design-contract-pass-3.md`). The pass 3 nitpick is for the implementer: Dependency readiness cites the intake at `CURRENT_SPRINT.md:348`, which is the F-X324 to F-X327 intake heading. Re-pin by heading text. F-X330 owns the carriage return and table delimiter fidelity in the shared body writer.

Checklist note, 2026-11-13, claude INT at batch integration: the local items are implemented and evidenced in `~/rdocx-temp-custody-20261112/s961-f324-impl-1`, and the worker ticked them in its behaviour commit. Predecessor RED and fixed GREEN held, N1 to N6 were RED, microscope pass 1 found that trimming before escaping was unpinned, and the story-only four-space heading leg closed it with the reviewer's N11 RED. Pass 2 ended at 0 defects and 0 smells. A hostile 45-paragraph document let no raw HTML, comment or script link through the story section. Entity reference decoding found by pass 1 is folded into F-X330 under Q-F330-4.

## Local provider checkpoint, 2026-11-13

The claude INT approves the scoped local gate as the genuine LOCAL provider gate for F-X330, which depends on the escaping helper. It actually passed predecessor RED and fixed GREEN, mutants N1 to N6 and N11, strict lint, format and prose, a hash harness with 49 entries matching, and independent microscope passes 1 and 2 ending at 0 defects and 0 smells. The source is integrated at `1b57631f`, the squash of the reviewed worker head `155e0c1a`. The cargo publish dry run for the seven-package family and every final sprint obligation stay pending. No AS_BUILT or SPRINT_TRACKER entry is written here.
