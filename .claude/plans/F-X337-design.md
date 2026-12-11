# F-X337, Keep adjacent code runs as separate code spans in Markdown conversion

**Status**: completed
**Sprint**: S96.1
**Size**: S
**Depends on**: F-X335
**Test gate**: regression

Draft revision 3 of 2026-11-14, continued by the Codex INT under `/design F-X337 --draft`. The story is `### F-X337` in `docs/hld/14-development-backlog.md:9620-9628`, intake `docs/sprints/CURRENT_SPRINT.md:374-376`, registered by the user under Q-S961-INT-48 from the F-X335 design contract pass 1 and widened under Q-S961-INT-58 at canonical 2e681341. `DESIGN/` below is the custody directory `~/rdocx-temp-custody-20261112/s961-f337-design-1/`, and `F335/` is F-X335's, `~/rdocx-temp-custody-20261112/s961-f335-design-1/`. Revision 1's runs are in `DESIGN/logs/` and `DESIGN/probes/`, revision 2's in `DESIGN/r2/logs/` and `DESIGN/r2/probes/`.

Revision 2 folds in the INT's rulings on revision 1's open questions. Revision 1 is kept as `DESIGN/F-X337-design.rev1.md` (sha256 617ae476).

| Ruling | Where answered | How |
|---|---|---|
| Q-F337-2, folded in | Problem, Approach rule 6, A8, C10 to C13, M11 to M13 | A line break, column or page break or carriage return inside a code run is written as one space, as F-X330 writes a line ending inside a code span, and a no-break hyphen as `-`. A positional tab and a soft hyphen are written as the plain writer writes them, a tab and U+00AD, so the code branch drops no character the plain branch keeps |
| Q-F337-3, folded in | Problem, Approach rule 7, A9, C14, M14, M15 | A code-styled run in a complex field result keeps its code span, as one in a simple field result does. Its breaks are spaces |
| Q-F337-1, answered in revision 1 | A4 | An empty code run writes nothing |
| Q-F337-4, routed under Q-S961-INT-61 | Evidence method, A10, HLD qualification | No-break and soft hyphens and positional tabs inside a complex field result are lost by rdocx-oxml before the writer. F-X349 owns that shared projection repair. Whitespace-blind sweeps do not prove tab preservation |

**Pin.** F-X337 depends on F-X335, which edits the same writer. F-X335 is integrated at9e1ef01a and its local provider checkpointacafc383 is done. F-X337 is claimed from6ed1d078 on work/f-x337-codex. The revision2 design pin below remains historical. Revision 2 ran on a `git archive` export of canonical `sprint/s96.1` at 2e681341 (`DESIGN/r2/logs/base-head.txt`), which widens the backlog entry under Q-S961-INT-58, with F-X335 revision 4's product applied by `patch` (`F335/r3/probes/f335-fix.diff`, `f335-rdocx-html-lib.diff`, and revision 4's test, `F335/r4/probes/f335-body-test.diff`). That gives `crates/rdocx-html/src/markdown.rs` sha256 07ccb427, the predecessor of this plan, and revision 1's diff reproduces revision 1's prototype on it (7c45022b). No file in scope changed between revision 1's pin and 2e681341. Line citations into `markdown.rs` are at that predecessor. The INT re-pins onto F-X335's integration commit at claim, by content: the code-run branch of `collect_run_pieces` still wraps the run as a finished span and keeps only text and tabs, the complex field arm still writes every display segment as text, `push_piece` still joins equal marks, and `render_inline` still trims every piece.

Every run used toolchain 1.97.1, `--locked --offline --jobs 2`, `RUST_MIN_STACK=8388608`, its own export and target, `/private/tmp/s961-f337-base` and `-target` for revision 1, `/private/tmp/s961-f337-r2-*` for revision 2. The `cmarkgfm` wheels were downloaded into scratch, never into the repository. All scratch was removed with `rm -r` afterwards.

## Problem

`collect_run_pieces` writes an `HTMLCode` run as a finished code span at once (`markdown.rs:1035-1062`): a backtick string longer than any in the text, padding where needed, the text inside. `push_piece` (`:920-929`) then joins that span to the previous piece when their marks are equal. So two code runs with equal marks become `` `a``b` ``, and CommonMark reads the backtick string of length 2 in the middle as text, one span holding `` a``b ``. Across an owner boundary, a field, content control or insertion, F-X335 keeps the pieces apart, but with no emphasis nothing is written between them, so the spans touch as `` `c``c` `` with the same reading. An empty code run writes `` `` `` alone, which reads as two literal backticks, and next to another code run it breaks that run's span too. The same branch keeps only text and tabs, so a line break, carriage return, no-break hyphen, positional tab or soft hyphen inside a code run is dropped, and code `a`, a break, `b` is written `` `ab` ``. A code-styled run in a complex field result is written as plain text, because the field arm (`:1116-1177`) writes every display segment through the text path, while a simple field result keeps its span.

Predecessor RED, on Base plus F-X335 revision 4's product. Revision 2's harness fails 142,773 of 354,396 cases in space e in pulldown-cmark and 142,779 in cmark-gfm, 165,888 and 165,942 of 202,512 in the new space s, and 189,945 and 189,951 of 300,000 in space r (`DESIGN/r2/logs/space/base-*.log`). Every space e failure has two backticks touching in the output (`DESIGN/logs/space/pred-fail-kinds.log`). The body test of Test plan fails 1546 of its 4618 cases (`DESIGN/r2/logs/base-final-body.log`), and revision 1's prototype fails 257 of them, the new legs (`DESIGN/r2/logs/rev1-final-body.log`). Expected and actual text (`DESIGN/r2/logs/forms-pred.log`, `forms-fix.log`):

| Case | Document | Written by the predecessor | Both validators read | Written by this plan |
|---|---|---|---|---|
| Two code runs, one owner | code `c`, code `c` | `` `c``c` `` | one span `` c``c `` | `` `cc` `` |
| Across a simple field | code `c`, a simple field holding code `c` | `` `c``c` `` | one span `` c``c `` | `` `cc` `` |
| Bold code runs, one owner | bold code `a`, bold code `b` | `` **`a``b`** `` | one bold span `` a``b `` | `` **`ab`** `` |
| A backtick, then `c` | code `` ` ``, code `c` | `` `` ` ```c` `` | broken | `` `` `c `` `` |
| Empty code alone | an empty code run | `` `` `` | two literal backticks | nothing |
| Empty code between text | `a`, an empty code run, `b` | `` a``b `` | `` a``b `` | `ab` |
| Padded code twice | code ` c `, code ` c ` | `` `  c  ``  c  ` `` | broken | `` `  c  c  ` `` |
| Bold code across a field | bold code `c`, a simple field holding bold code `c` | `**`c`**__`c`__` | correct, two spans | unchanged |
| Code, then bold code | code `c`, bold code `c` | `` `c`**`c`** `` | correct | unchanged |
| A break inside a code run | code `a`, a line break, `b` | `` `ab` `` | `ab`, the break lost | `` `a b` `` |
| A carriage return inside a code run | code `a`, `w:cr`, `b` | `` `ab` `` | `ab` | `` `a b` `` |
| A no-break hyphen inside a code run | code `a`, `w:noBreakHyphen`, `b` | `` `ab` `` | `ab`, the hyphen lost | `` `a-b` `` |
| A code run in a complex field result | text `a`, a complex field whose result is code `c` | `ac` | `c` not code | `` a`c` `` |
| A page break inside a code run in a complex field result | code `a`, a page break, `b`, as a field result | `a` and `b` around a thematic break | broken | `` `a b` `` |

## Spec reference

- `docs/hld/10-bindings-spec.md`, "Word chart text export", the Word Markdown paragraph at lines 5257-5276, which says a code span writes each line ending in it as one space so no escape lands inside the span (lines 5269-5271).
- `docs/hld/12-testing-strategy.md:5526-5529`, the paragraph beginning "HTML parser errors and strict nesting checks", whose pinned official cmark-gfm parser uses tables and strikethrough.
- `.claude/plans/F-X330-design.md:325`, the INT clarification that a line ending inside a code span is written as one space and the padding is decided on the text as held.
- `F335/F-X335-design.md`, rule 1 (hard boundaries judged with real neighbours) and rule 5 (a hyperlink that writes nothing), which this story builds on.
- CommonMark 0.31.2, "Code spans": a code span begins with a backtick string and ends with a backtick string of equal length, one leading and trailing space are stripped when both are present and the content is not all spaces, and line endings become spaces.

## Approach

### The choice

All product changes are in `crates/rdocx-html/src/markdown.rs`.

1. **Code as a mark.** `Marks` gains `code: bool`. A code run's raw text is pushed as a piece with `code` set, not as a finished span. `push_piece` joins it to the previous code piece when the marks are equal, as for any text, so code runs in one owner with equal marks share their raw text.
2. **Joined before written.** In `render_inline` a code piece is never trimmed, since its spaces are written inside the span. Two code cores with nothing written between them would touch, so they share one core: in one owner when their marks are equal, and across a hard boundary when neither carries bold, italic or strikethrough, since F-X335 closes every span there and so writes a delimiter whenever one is open. With emphasis, the delimiters at the boundary separate the spans, and each keeps its own, as `**`c`**__`c`__`.
3. **Written once.** Every code core is then written as one span by `code_span`, the code `collect_run_pieces` held before, unchanged: the backtick string, the padding decided on the text as held, each line ending as one space. This happens before the delimiters are judged, so F-X335's flanking sees the backticks it writes.
4. **An empty code run writes nothing.** `push_piece` drops empty text, so an empty code run leaves no piece. The INT folded this into F-X337 under Q-F337-1.
5. **A page break is not code.** `push_inline` splits a segment at a piece equal to the writer's page break. A code run whose raw text is exactly that text is code, so the split now requires the piece not to be code.
6. **Special content inside a code run (revision 2, Q-F337-2).** A line, column or page break and a carriage return are written as one space, as a code span shows a line ending. A no-break hyphen is written `-`, the character a reader sees. A positional tab is a tab and a soft hyphen U+00AD, as the plain writer writes them.
7. **A code run in a complex field result (revision 2, Q-F337-3).** The field arm writes a display segment whose result-run properties name the code style as a code piece, not through the text path, so it joins and spans like any code run, and its column and page breaks, which the segment holds as U+000B and U+000C, are spaces (`code_text`). The style test is the one `collect_run_pieces` held, moved to `is_code`.

### Why join rather than separate

Two code spans can only stay apart if something non-backtick is written between them, since adjacent backtick strings form one string. A visible character changes the document text. Raw HTML such as `<!-- -->` is dropped by the workspace's own importer with a diagnostic, like the `<strong>` F-X335 avoids. Joining writes exactly the document text as code, which the backlog allows: "or merge them into one span with the same text, whichever renders the document text as written". A reader sees one code span where Word shows two adjacent code runs with no visible gap between them.

Across an owner boundary with no emphasis, the join crosses the owner. F-X203's rule against merging across owners concerns emphasis spans, and F-X335 keeps it for them. A code span carries no mark a reader could see split, so joining loses nothing visible. With emphasis the owners keep separate spans, as rule 2 says.

### The product change

The prototype is `DESIGN/r2/probes/markdown.fix.rs` (sha256 0f703925), rustfmt-clean and clippy-clean, as `DESIGN/r2/probes/f337-fix.diff` (sha256 dfcf30de, 156 changed lines) against F-X335's `markdown.rs` (07ccb427). Its change from revision 1's prototype (7c45022b) is `DESIGN/r2/probes/f337-rev1-to-rev2.diff` (sha256 bb17ca11). In outline:

```rust
struct Marks {
    strike: bool,
    bold: bool,
    italic: bool,
    code: bool, // a code run's raw text, written as a span once joined
}

fn code_span(raw: &str) -> String; // moved out of `collect_run_pieces`, unchanged
fn is_code(properties: Option<&CT_RPr>, styles: &CT_Styles) -> bool; // the style test, moved
fn code_text(text: &str) -> String; // a field segment's U+000B and U+000C as spaces
```

`collect_run_pieces` pushes `raw` with `Marks { code: true, ..marks }`, after writing each break and carriage return in the run as a space, a no-break hyphen as `-`, a positional tab as a tab and a soft hyphen as U+00AD. Its field arm writes a display segment that `is_code` finds in the code style as `code_text(text)` with the code mark, and every other segment as before. `Marks::overlay` carries `code`. `push_inline` tests `text == PAGE_BREAK && !marks.code`. In `render_inline`, a code piece bypasses trimming and joins the previous core when no gap lies between them, their marks are equal, and either no hard boundary lies between them or the marks are code alone. Then each code core becomes `code_span(core)` before the spans are built. No public signature, type, module or file changes, and no trait or generic is added.

### Semver

No public signature changes. Word Markdown output changes only where a code run meets another code run with nothing written between them, for an empty code run, for a break, carriage return, no-break hyphen, positional tab or soft hyphen inside a code run, and for a code-styled run in a complex field result. Python `Document.to_markdown`, WASM `to_markdown` and CLI `convert --to md` change in exactly those cases, a patch-level fidelity fix.

## Consumer map

| Rule | Entry points and outputs | Shared provider and caller policy | Lifecycle stages compared |
|---|---|---|---|
| Code runs that meet read as code | `rdocx_html::to_markdown`, `to_markdown_with_charts`, `Document::to_markdown` and `to_markdown_with_diagnostics`, Python `Document.to_markdown`, WASM `to_markdown`, CLI `convert --to md` | `collect_run_pieces`, `push_piece`, `render_inline`, `code_span` | Predecessor against fix on one document, read by pulldown-cmark in the test and by cmark-gfm in the harness |
| Code spans in headings, list items, quotes and cells | `emit_paragraph`, `collect_cell_text` | The same `collect_paragraph_text` path, then F-X330's `one_line` and block escaping on the written text | F-X330's `CODEPARA`, `HEADCODE`, `CELLCODE` and `CODEPAD` legs, unchanged |
| Code block paragraphs | `HTMLPreformatted` and `HTMLQuotedPreformatted` paragraphs (`markdown.rs:265-279`) | A fenced block from the paragraph text, not runs | Unaffected |
| Markdown import | `Document::from_markdown` | pulldown-cmark, code spans imported as `HTMLCode` | One span imports as one code run |
| Excluded | rpptx Markdown | Its own writer | Inventory only |

## Behavior contracts and evidence

| Surface or placement | Exact behavior and boundary examples | Primary source identity and location | Local discriminator or pending evidence |
|---|---|---|---|
| Code runs in one owner | Equal marks share one span. `c`, `c` gives `` `cc` ``. Bold `a`, bold `b` gives `` **`ab`** `` | CommonMark code spans | A1, A3 |
| Across a hard boundary | No emphasis: one span, `` `cc` ``. Emphasis: a span each, `**`c`**__`c`__` | F-X335 rule 1, CommonMark code spans | A1, A3 |
| Different marks | A delimiter separates them. `c`, bold `c` gives `` `c`**`c`** `` | Existing writer | A1, A3 |
| Text beside code | Unchanged. A text backtick is escaped, `` \``c` `` | Existing writer | A3 |
| Empty code run | Writes nothing. `a`, empty code, `b` gives `ab` | Document text | A4 |
| Padding | Decided on the joined text as held. ` c `, ` c ` gives `` `  c  c  ` `` | F-X330 INT clarification | A3 |
| A code run holding the page break text | A code span, `` `  ---  ` `` | `push_inline` | A5 |
| Special content inside a code run | Breaks and carriage returns one space, a no-break hyphen `-`, a positional tab a tab, a soft hyphen U+00AD. Code `a`, a break, `b` gives `` `a b` ``, with a no-break hyphen `` `a-b` `` | F-X330 INT clarification, CommonMark code spans | A8 |
| A code run in a complex field result | A code piece, joined like any code run. Text `a`, a field with result code `c`, gives `` a`c` ``, and code `c` before it gives `` `cc` ``. Its page or column break is a space | `is_code`, `code_text` | A9 |
| A no-break or soft hyphen or positional tab in any complex field result | Lost before the writer by rdocx-oxml on this prototype. F-X349 owns the projection repair. Sweep character comparisons exclude whitespace, so tab preservation needs the separate projection discriminator | `crates/rdocx-oxml/src/text.rs:10007-10022`, `content_text` | A10, answered Q-F337-4 |

## Dependency readiness

The backlog declares F-X335 as the provider. Its reviewed implementation is integrated at9e1ef01a and its verified local provider checkpointacafc383 is done with owner cleared. Its plan remains approved with final acceptance riders pending. Its product is9bb2300a, including the dual Unicode flanking readings and documentation/method cleanup from clarification57ab2f54. This revision's executed F-X337 evidence still uses the older F-X335 product 07ccb427 and is labelled accordingly. Composition with 9bb2300a is now observed as product b6398b97, with the seven focused tests passing and an independent 41,600-case Unicode/code matrix passing both readers.

The contract relies on F-X335's hard-boundary and empty-hyperlink rules. Its approved contract permits dependent design, while claim and implementation still require actual F-X335 integration and completion. The current provider clarification composition is checked by the observed focused and independent matrix evidence below. Before claim, authenticate the integrated provider by content and rerun affected local predecessor controls. A provider change to the core loop or code branch requires this plan to be revised. F-X330 is done, and its code-span padding and line-ending rules remain unchanged.

## Evidence method

### Document-level harness

`DESIGN/probes/space.rs.txt` is an untracked `#[cfg(test)]` module appended to `rdocx-html`'s `lib.rs` in the design export only, the same method as F-X335 revision 3's zero-width sweep. It builds paragraph XML, writes it with `to_markdown(&HtmlInput)`, the writer `Document::to_markdown` calls, and splits the output at a sentinel paragraph between cases. Each line records the Markdown, the visible characters and a hex digit of marks per character, with code as bit 8. The judges are `DESIGN/probes/f337judge.rs`, an untracked rdocx example reading with pulldown-cmark 0.13.6 (`Event::Code` sets the code bit), and `DESIGN/probes/judge.py` over cmark-gfm 0.29.0.gfm.13 through the `cmarkgfm` 2025.10.22 binding (wheel sha256 974eb8a6), reading `<code>`, the same leg F-X335's Q-F335-2 accepted.

Revision 2's harness, `DESIGN/r2/probes/space.rs.txt`, builds each core from run content XML, so a code run can hold a break, a carriage return or a special character, and adds separators for a complex field result.

| Space | Cases | Cores | Between cores |
|---|---|---|---|
| e, exhaustive, revision 1's | 354,396 | 1 to 3 of text `a`, text `` ` ``, code `c`, code `` ` ``, code ` c `, an empty code run, code of two spaces, each with no mark, bold, italic or strikethrough | adjacent runs, the next core in a simple field, a space run, a space run then a simple field |
| s, exhaustive, special content | 202,512 | 1 to 3 of text `a`, code `c`, and code runs holding a line break, a carriage return, a no-break hyphen, a break alone, a positional tab or a soft hyphen between `a` and `b`, with no mark or bold | adjacent, the next core in a simple field, a line break run, the next core as a complex field result, a carriage return run, a plain no-break hyphen run, a space run |
| r, random, seed 3372 | 300,000 | 2 to 6 of all the kinds above, plus text `a&` and `\`, code `` a`b ``, ` `` ` and a code run holding a page break, any of the 8 mark sets | all nine separators, the hyperlink included |

Failing cases, pulldown-cmark and cmark-gfm (`DESIGN/r2/logs/space-run.log`, per space and judge under `DESIGN/r2/logs/space/`):

| Build | Space e | Space s | Space r |
|---|---|---|---|
| Predecessor, F-X335 revision 4's product, 07ccb427 | 142,773 and 142,779 | 165,888 and 165,942 | 189,945 and 189,951 |
| Revision 1, 7c45022b | 0 and 0 | 132,276 and 132,276 | 132,867 and 132,867 |
| Revision 2, 0f703925 | **0 and 0** | 14,144 and 14,144, every one A10's shape | 9,703 and 9,703, every one A10's shape |

Every remaining revision 2 failure differs from the document only by a lost code-styled no-break hyphen or soft hyphen (`DESIGN/r2/logs/space/fix-s-fail-kinds.log`, `fix-r-fail-kinds.log`). In space s each one has that hyphen inside a code run held in a complex field result, 7,136 with a no-break hyphen and 7,008 with a soft hyphen. rdocx-oxml builds a complex field's display segments with `CT_R::content_text`, which writes nothing for a special character other than a carriage return (`crates/rdocx-oxml/src/text.rs:10007-10022`), so the hyphen is gone before the writer sees the segment. The same holds for a plain run in a complex field result, in every build. That is answered Q-F337-4, owned by F-X349 outside `markdown.rs`. The same projection also drops positional tabs in plain and code-styled complex field results. The judges compare non-whitespace characters, so the zero unexplained failure result proves no tab or break preservation. Exact break forms in the body test prove the selected code-span normalization separately. F-X349 must use a discriminator that observes the positional tab itself. Excluding the declared hyphen losses, revision 2 has zero unexplained failures in every space.

Revision 2 writes the same Markdown as revision 1 in all of space e. It changes 199,700 outputs in space s and 243,677 in space r against revision 1, the cases that hold a break, carriage return, special character or code field result. Against the predecessor, revision 1 changed 143,572 outputs in space e and 97,651 in its own random space, of which 793 and 117 read as written before too, mostly empty code runs that happened to read as whitespace (`DESIGN/logs/space/fix-vs-base-correct-changes.log`).

## Acceptance criteria

Body fixture, built in code in the new rdocx test: one paragraph per case, two runs. Each run is text `a`, text `` ` ``, code `c`, code `` ` ``, code ` c `, an empty code run or code `` a`b ``, with no mark, bold, italic or strikethrough. Between them: adjacent runs, the second in a simple field, the second in a hyperlink, a space run, or a line break. That is 7 by 4 by 7 by 4 by 5, 3920 paragraphs, and one more for a code run holding the page break text. A second matrix pairs text `a`, code `c`, and code runs holding a line break, a carriage return or a no-break hyphen between `a` and `b`, or a break alone, with no mark or bold, adjacent, the second in a simple field, the second as a complex field result, a carriage return run between, or a plain no-break hyphen run between, 720 paragraphs less the 24 that hold a no-break hyphen in a code run that is a complex field result, A10's shape, so 696. One more holds a page break inside a code run in a complex field result. A sentinel paragraph follows each case. The Markdown comes from `Document::from_bytes(..).to_markdown()`.

| ID | Input or setup | Expected observation or refusal | Consumers | Local test | Final gate or pending evidence |
|---|---|---|---|---|---|
| A1 | The body fixture | Every non-whitespace character reads with exactly its document marks and code bit under pulldown-cmark 0.13.6 | Body, Python, WASM, CLI | `markdown_adjacent_code_runs_read_as_written` in `crates/rdocx/tests/regression_test.rs` | The harness, cmark-gfm leg, 0 failing |
| A2 | Harness spaces e, s and r | 0 failing in both validators, apart from A10's declared shape, every remaining failure being only a lost code-styled no-break or soft hyphen in a complex field result | `render_inline`, `collect_run_pieces` | Design evidence, `DESIGN/r2/logs/space-run.log`, `DESIGN/r2/logs/space/fix-*-fail-kinds.log` | Rerun at the final gate from custody |
| A3 | Named forms | `` `cc` ``, `**`c`**__`c`__`, `` `` `c `` ``, `` `  c  c  ` ``, `` \``c` ``, `` `c`[`c`](https://example.com/) ``, `` `c`**`c`** `` and `` `c` `c` `` are each one written paragraph | Body | Same test, exact forms | none |
| A4 | An empty code run, alone or between text | Writes nothing | Body | Same test, `a` and an empty code run read as `a` | none |
| A5 | A code run holding `\n\n---\n\n` | `` `  ---  ` ``, read as code | Body | Same test, its own paragraph and exact form | none |
| A6 | Existing Markdown and exporter controls, F-X330's code-span legs, F-X335's test | Unchanged. No existing expectation moves | Body, tables, charts, round trips, CLI | Test plan list | Final gate |
| A8 | A break, carriage return or no-break hyphen inside a code run, beside other runs and in field results | Breaks one space, the hyphen `-`, read as code. `` `a b` ``, `` `a-b`a ``, `` `a bc` `` | Body | Same test, second matrix and forms | Harness space s |
| A9 | A code-styled run in a complex field result | A code span, joined like any code run. `` a`c` ``, `` `cc` ``, and `` `a b` `` for a page break inside it | Body | Same test, second matrix, its own paragraph, forms | Harness spaces s and r |
| A10 | A no-break or soft hyphen or positional tab inside any run of a complex field result | Omitted by the shared field display projection on this prototype. F-X349 owns the repair under answered Q-F337-4. The F-X337 body test excludes the declared hyphen cases, and its whitespace-blind readings cannot prove positional-tab preservation | rdocx-oxml and every display projection consumer | F-X349 must observe the projected characters, including the tab, directly | F-X349 and final integrated sweeps. This is pending acceptance, not a waived loss |
| A7 | Seven harness samples | Markdown and every hashed artefact unchanged | `generate_all_samples`, harness | Design evidence | Hash harness at final gate |

Backlog promises: adjacent code runs read as code spans as written (A1, A2, A3), checked against pinned pulldown-cmark and cmark-gfm with an exhaustive neighbour leg (A2), joined into one span with the same text where no separation is possible (Approach), predecessor RED and fixed GREEN (Test plan), independent review and its own labelled commit (checklist), and the harness result declared (Hash harness).

## Test matrix

| Case | Modes or state combined | Expected difference or agreement | Wrong implementation rejected |
|---|---|---|---|
| C1 | Code runs meeting in one owner and across a field | One span | The predecessor, which wraps each run at once |
| C2 | Code runs across a field with no emphasis | One span | M1, no join across a hard boundary |
| C3 | Code runs across a field with emphasis | A span each | M2, a join across a hard boundary whatever the marks |
| C4 | Padded code runs | Spaces kept inside the span | M3, code trimmed like text |
| C5 | A code run holding the page break text | A code span | M5, the page-break test without the code check |
| C6 | An empty code run | Nothing written | M6, an empty code run written as `` `` `` |
| C7 | Code runs with different marks | A span each, a delimiter between | M7, a join on the code mark alone |
| C8 | Any code run | Written as a code span | M8, the code mark left unset |
| C9 | Code runs with a space between | Two spans and the space | M10, a join across a gap |
| C10 | A break or carriage return inside a code run | One space inside the span | M11, the break dropped |
| C11 | A no-break hyphen inside a code run | `-` inside the span | M12, the hyphen dropped |
| C12 | The same | `-`, not U+2011 | M13, the hyphen written as U+2011 |
| C13 | A code run beside a carriage return run or a no-break hyphen run | A span each, the break or `‑` between | covered by C1 to C9 |
| C14 | A code-styled run in a complex field result | A code span | M14, the code style ignored in a complex field result |
| C15 | A page break inside a code run in a complex field result | One space inside the span | M15, U+000B and U+000C left in the span |

Re-screened on the revision 2 prototype (`DESIGN/r2/logs/final-and-mutants.log`, per mutant `DESIGN/r2/logs/mutants/Mn.log`, `Mn-forms.log` and `Mn-html.log`, diffs `DESIGN/r2/probes/mutants/markdown.Mn.diff`). M11 to M15 cover the revision 2 rules and were rendered over spaces s and r. M1 to M10 cover revision 1's rules, whose code is unchanged. Revision 1 screened them over spaces e and r (`DESIGN/logs/gates-and-mutants.log`), and revision 2 reruns them over the new space s. Only outputs that differ from the prototype were judged by both validators. Failing counts are the same in both and include, where present, cases of A10's shape that also differ. Forms were compared through `DESIGN/r2/probes/forms.sh`, and `cargo test -p rdocx-html` passed for every mutant. `markdown.rs` was restored to the prototype and verified (sha256 0f703925). M4 is the predecessor itself. The thirteen actual mutant artifacts are M1, M2, M3, M5, M6, M7, M8, M10, M11, M12, M13, M14 and M15. No M9 artifact exists, and the retained numbering is not a count of executed mutants.

| Mutant | Change | Outputs differing from the prototype | Failing among them | Forms changed | Verdict |
|---|---|---|---|---|---|
| M1 | no join across a hard boundary | s 21,560, revision 1: e 4,560, r 772 | all of them | 2 | RED |
| M2 | a join across a hard boundary whatever the marks | s 21,560, revision 1: e 13,680, r 5,522 | s 3,632, revision 1: 0 | 2 | RED |
| M3 | code trimmed like text | s 66,598, revision 1: e 224,744, r 160,089 | s 57,718 | 3 | RED |
| M5 | the page-break test without the code check | 0 in every space | 0 | the page-break text, a thematic break | RED on the forms and the body test's page-break leg |
| M6 | an empty code run written as ` `` ` | s 0, revision 1: e 130,884, r 93,629 | revision 1: e 130,085 and 130,091 | 2 | RED |
| M7 | a join on the code mark alone | s 41,160, revision 1: e 44,400, r 33,753 | s 35,866 | 1 | RED |
| M8 | the code mark left unset | s 200,886, revision 1: e 326,160, r 277,613 | s 196,756 | 22 | RED |
| M10 | a join across a gap | s 39,102, revision 1: e 16,208, r 5,256 | s 1,456, revision 1: 0 | 2 | RED |
| M11 | a break or carriage return inside a code run dropped | s 143,982, r 161,222 | s 8,184, r 4,909 | 4, such as `` `ab` `` | RED |
| M12 | a no-break hyphen inside a code run dropped | s 61,098, r 50,902 | all of them | 1 | RED |
| M13 | a no-break hyphen inside a code run written as U+2011 | s 61,098, r 50,902 | all of them | 1 | RED |
| M14 | the code style ignored in a complex field result | s 47,264, r 62,791 | s 40,896, r 54,598 | 5 | RED |
| M15 | a page or column break in a code-styled field result left as U+000C or U+000B | s 0, r 4,765 | r 151 | 2, the field page and column break forms | RED |

The body test holds every form above, so each mutant is RED there too. The implementer reruns them against the body test itself.

Omitted axes: headings, list items, quotes and table cells write the same `collect_paragraph_text` output, then F-X330's `one_line` and block escaping, which run on the written span as before. F-X330's code-span legs (`CODEPARA`, `HEADCODE`, `CELLCODE`, `CODEPAD`) pass unchanged. Code inside a complex field result changes from plain text to a code span under rule 7 and A9 (answered Q-F337-3). Its field projection omissions remain the separately owned F-X349 acceptance. Bindings call `Document::to_markdown` with no further processing.

## Rejected alternatives

- **Separate the spans with an HTML comment,** `` `c`<!-- -->`c` ``. Two spans as Word has them, but raw HTML, which the workspace's importer drops with a diagnostic and a safe-mode renderer strips.
- **Separate them with a zero-width character.** Changes the document text.
- **Unwrap and rewrap finished spans where they meet.** Parsing the writer's own output back is fragile, and the padding rule needs the text as held.
- **Keep separate spans across owners with no emphasis.** Impossible without one of the two forms above.
- **A no-break hyphen as U+2011 inside a code span, as the plain writer writes it.** The INT chose `-`, the character a reader sees, under Q-F337-2. M13 pins the choice.
- **Repair complex-field hyphen and positional-tab omissions here.** The shared field projection reaches every text reader, so F-X349 owns that repair under answered Q-F337-4.

## Test plan

| Timing | Category | Test | Asserts |
|---|---|---|---|
| local scoped | regression | New `markdown_adjacent_code_runs_read_as_written` in `crates/rdocx/tests/regression_test.rs`, a top-level `#[test]` directly after F-X335's `markdown_emphasis_reads_as_emphasis_beside_every_neighbour`, anchored by function name. rustfmt-clean and clippy-clean text `DESIGN/r2/probes/body-test-block.rs` (sha256 e763f9af), as `DESIGN/r2/probes/f337-body-test.diff` (sha256 accf988d) against F-X335 revision 4's test file | A1, A3, A4, A5, A8, A9 |
| local scoped | regression | Predecessor: the claim Base with only the new test, own `CARGO_TARGET_DIR`, `cargo test --locked --offline -p rdocx --test regression_test -- markdown_adjacent_code_runs markdown_emphasis_reads fx203_markdown markdown_line_endings` | RED in the new test only: 6 passed and 1 failed, **1546 of 4618 cases do not read as written**, the first an empty code run after `a`, written `` a`` `` (`DESIGN/r2/logs/base-final-body.log`). F-X335's test and the `fx203_markdown` and F-X330 controls pass. Revision 1's prototype fails 257 of 4618, the revision 2 legs (`DESIGN/r2/logs/rev1-final-body.log`) |
| local scoped | regression | Fixed source, the same command, and `cargo test --no-fail-fast -p rdocx-html` | GREEN, 7 passed (`DESIGN/r2/logs/fix-final-body.log`), then 15, 9 and 1 passed (`DESIGN/r2/logs/fix-rdocx-html.log`). The first run, before the 24 cases of A10's shape were left out of the second matrix, failed exactly those 24 (`DESIGN/r2/logs/fix-body-try1-declared-shape.log`) |
| local scoped | regression | The thirteen named mutant artifacts, M4 separately as predecessor and no M9, with sha256 and verified restore, each against the new test, the harness and `rdocx-html` | All thirteen RED, as the Test matrix records |
| local scoped | regression | Controls on the fixed source: `cargo test -p rdocx --lib -- markdown fx217 roundtrip fx281_chart`, `cargo test -p rdocx --test regression_test -- accepted_ every_exporter_writes_what_the_text_readers_read fx203_markdown unrendered_number_formats_survive_without_decimal_coercion markdown_line_endings markdown_emphasis markdown_adjacent_code`, the whole CLI integration binary | 26, 44 and 129 passed (`DESIGN/r2/logs/fix-lib-controls.log`, `fix-regression-controls.log`, `fix-cli.log`) |
| local scoped | risk rider | `cargo fmt --all --check`, `cargo clippy -p rdocx-html -p rdocx -p rdocx-cli --all-targets --all-features -- -D warnings`, `python3 scripts/prose_check.py` | Pass (`DESIGN/r2/logs/fix-fmt.log`, `fix-clippy.log`). Revision 1's first clippy run caught `type_complexity` in the test, fixed then (`DESIGN/logs/fix-clippy-try1-type-complexity.log`) |
| local scoped | oracle | The harness, spaces e, s and r, through both judges, on the predecessor, revision 1 and the fixed source | 0 failing on the fixed source apart from A10's declared shape, the predecessor and revision 1 RED as Evidence method records |
| final sprint | oracle | The harness rerun from custody, with F-X335's legs | 0 failing |
| final sprint | risk rider | `/verify --full` with the hash harness and the Python suite | Pass, harness unchanged |

Test gate: regression.

## HLD impact

- `docs/hld/10-bindings-spec.md`, "Word chart text export", in the Word Markdown paragraph, after "A code span writes each line ending in it as one space, which is how a reader renders it, so no escape lands inside the span." (lines 5269-5271), add: "Code runs that meet with nothing written between them share one code span, so no backtick of one joins the other's span as text, and an empty code run writes nothing. Inside a code run a break or carriage return is written as one space and a no-break hyphen as `-`, and a code run in a complex field result keeps its code span, as one in a simple field result does. The shared field display projection currently omits no-break and soft hyphens and positional tabs in a complex field result."
- None in HLD 14. The story's sentence already allows joining.

## Risk routing

- **Shared semantic behavior with multiple consumers**: body, Python, WASM and CLI share the one writer, compared on the same documents.
- **External oracle comparison**: pulldown-cmark 0.13.6 pinned in `crates/rdocx/Cargo.toml:43`, cmark-gfm 0.29.0.gfm.13 through the `cmarkgfm` binding, not the pinned executable sha256 f05a86b6, as F-X335's Q-F335-2 accepted.
- **Grammar, scope, compatibility mode**: CommonMark code-span grammar, backtick strings, padding and line endings, with zero, one and many code runs at a boundary.
- **Public API of a published crate**: no signature changes. Output changes as Semver states.
- Not triggered: no OOXML parser or serializer, unit, layout, crate edge, trait, generic, module, file, flag or binding change. `Marks` gains a private field.

## Hash harness

Unchanged. The harness hashes DOCX parts, PNG and PDF (`scripts/hash_harness.py:30-48`), none of which the Markdown writer produces. On the revision 2 prototype, `python3 scripts/hash_harness.py --check` reported 49 entries matching (`DESIGN/r2/logs/fix-hash-harness.log`). `generate_all_samples` also writes a `.md` per sample, and all seven are byte-identical to the predecessor's (`DESIGN/r2/logs/samples-compare.log`, against `F335/out/samples-pred/`, which F-X335 leaves unchanged). They hold no backtick and so no code span, so no difference is declared.

## Timing

`render_inline` runs per piece and per boundary. The change moves the span writing from each code run to each joined code core, the same characters written once, so it adds no per-character work. No timing control is needed.

## Implementation checklist

- [x] Re-pin onto F-X335's integration commit by content as Pin states. F-X335 is done, and F-X337's claim follows F-X335's integration
- [x] Predecessor RED with only the new test added, own target
- [x] Product as `DESIGN/r2/probes/f337-fix.diff`
- [x] GREEN, then the thirteen named mutants with sha256 and verified restore, M4 separately as predecessor and no M9 artifact
- [x] The harness with the custody judges and scripts, logs in custody
- [x] Controls, fmt, clippy, prose check
- [x] The HLD 10 sentence
- [x] Independent `/microscope` review
- [x] Labelled behaviour commit `F-X337, keep adjacent code runs as code spans in Markdown conversion`, with `Tests,` and `Harness, unchanged` trailer lines

## Contract closure

Every promised behaviour has an entry point and an A-ID: code runs meeting in one owner and across a boundary (A1, A2, A3), the empty code run (A4), the page-break text (A5), special content inside a code run (A8), a code run in a complex field result (A9), unchanged controls (A6) and samples (A7). A10 records the two hyphen and positional-tab omissions in rdocx-oxml, owned by F-X349. Neither whitespace-blind sweep agreement nor F-X337 completion closes that separate projection acceptance. The join rule, the empty-run rule, the page-break check, the special-content rule and the field-result rule are each stated once, in Approach. No public signature, cached projection, numeric conversion or XML placement is involved. The plan is approved. Local implementation review and final sprint acceptance remain pending.

## Open questions

| ID | Affected F-IDs and A-IDs | Decision and recommendation | Status and answer/source |
|---|---|---|---|
| Q-F337-1 | F-X337 A4, C6, M6 | An empty code run writes `` `` ``, two literal backticks, alone or between text. It is the same span writer and the exhaustive leg reaches it. Recommended: in scope, an empty code run writes nothing, as the document shows nothing | Answered: in scope, folded into F-X337 by the INT on 2026-11-14 after F-X335 contract pass 3 found the same literal two-backtick span from an empty code-styled run, the same code-span writer |
| Q-F337-2 | none in F-X337 | Found while designing F-X337, before and after it: a code run drops a line break, a carriage return or a no-break hyphen inside it, so code `a`, a break, `b` is written `` `ab` `` where a plain run writes `a  \nb` (`DESIGN/logs/findings.log`). The code branch of `collect_run_pieces` keeps only text and tabs. Recommended: a new F-ID after F-X337 that writes each such item as the character a reader would see in a code span, a space for a break as F-X330 writes a line ending | Answered: folded into F-X337 by the claude INT on 2026-11-14 under Q-S961-INT-58, at canonical 2e681341. A break or carriage return is one space, a no-break hyphen `-` |
| Q-F337-3 | none in F-X337 | A code-styled run in a complex field result is written as plain text, `c`, where a simple field result keeps `` `c` ``, because a complex field's display segments carry only bold, italic and strikethrough (`DESIGN/logs/findings.log`). Recommended: a new F-ID after F-X337, so a complex field result keeps its code style as a simple one does | Answered: folded into F-X337 by the claude INT on 2026-11-14 under Q-S961-INT-58, at canonical 2e681341 |
| Q-F337-4 | none in F-X337, A10 | A no-break hyphen, soft hyphen or positional tab inside any run of a complex field result, code-styled or not, is lost before the Markdown writer: rdocx-oxml builds the field's display segments with `CT_R::content_text`, which writes nothing for a special character other than a carriage return (`crates/rdocx-oxml/src/text.rs:10007-10022`). The harness finds 14,144 such cases in space s and 9,703 in space r, every one only a lost hyphen. Selected: F-X349 after F-X337 projects a no-break hyphen, a soft hyphen and the positional tab into a field's display segments, checked against every reader of that projection, not a change inside F-X337 | Answered: F-X349 registered under Q-S961-INT-61, with the positional tab explicitly in HLD 14. The Codex INT adopts the review recommendation by the standing user ruling. No field-projection implementation is included here |

## Independent contract pass 1 and revision 3 disposition

The completed independent report is `.claude/reviews/F-X337-design-contract-pass-1.md`, reviewer `/root/contract_337`, 0 defects, 2 smells and 3 nitpicks. Its exact older-provider inputs and actual child results are retained in `/private/tmp/s961-f337-codex-c1/`. It independently reproduced RED 6 passed and 1 failed, 1546 of4618 failing, then GREEN7, all thirteen body-test mutants RED, all seven sample files unchanged and49 hash entries matching. Spaces e/s/r reproduce the declared counts, with zero undeclared losses in either reader. Historical designer mutant sweep counts remain attributed to the designer.

S1 is addressed in the projection contract, evidence limitation, A10, Q-F337-4 and HLD qualification, with the actual repair assigned to existing F-X349. S2 is addressed by the corrected omitted-axis sentence. Nitpick1 is addressed by the current dependency state and answered Q-F337-4. Nitpick2 is addressed by listing all thirteen artifacts, predecessor M4 and absent M9. Nitpick3 removes the stray trailing spaces in the bold joined-code form. No new finding or scope reduction is introduced.

Revision 3 is approved after the observed current-provider composition and independent contract pass 2. At design approval the integrated-provider checkpoint was pending. It is now satisfied by acafc383 before claim6ed1d078. The F-X349 repair remains pending. The earlier custody draft and partial review are retained unchanged.

## INT approval, revision 3

The Codex INT approves revision 3 on 2026-11-14 after independent contract pass 2 (`.claude/reviews/F-X337-design-contract-pass-2.md`) reports zero defects, zero smells and zero nitpicks. The current F-X335 clarification composes as markdown.rs b6398b97, lib.rs ca7f8bc9 and regression_test.rs e5815cf0. The INT's actual focused command passed all seven tests, including the extended F-X335 test, and the independent reviewer observed zero failures in 41,600 Unicode/code cases in both pinned readers. Source, artifact, profile and raw log identities are in the review and /private/tmp/s961-f337-codex-r3/logs. No final acceptance is inferred.

The reviewer disclosed one invalid wrong-directory probe that selected a target from another tree, contrary to the standing target-isolation rule. It compiled nothing and is excluded from evidence. Its raw log, exit and provenance are retained. The corrected independent probe authenticated the manifest and used fresh exclusive generator and judge targets. The INT accepts only that valid source/artifact chain.

F-X335's actual provider checkpointacafc383 satisfied the claim barrier for6ed1d078. F-X349 retains its projection repair. If the final F-X335 source changes after this content pin, refresh the affected composition evidence before claim. Final sweeps, pinned executable and full union riders remain pending.

## Claim readiness and approved local provider checkpoint

F-X335 is integrated at9e1ef01a and its actual provider checkpoint is committed at acafc383. BACKLOG and CURRENT_SPRINT mark it done, run state completed with owner cleared, while its plan and all final rider debt remain as approved. The exact writer product is still9bb2300a, so the observed composition b6398b97 remains applicable. Re-pin source and regression inputs at the immutable claim Base. This supersedes historical present-tense statements above that F-X335 is still in progress.

The INT approves a genuine LOCAL provider gate for F-X349: the committed `markdown_adjacent_code_runs_read_as_written` with actual claim-Base RED and fixed GREEN, extended F-X335 regression and five controls, all thirteen required actual body-test mutants, applicable scoped controls/fmt/clippy, and independent0defects0smells0nitpicks. The other mandatory local sweeps and sample comparisons must also be completed before preparation. No pending native oracle is substituted for this local discriminator.

Only after this gate and integration may the bounded provider checkpoint set existing run state completed and BACKLOG/CURRENT_SPRINT done with owner cleared. Its integrated source must be an ancestor of every consumer Base. Keep this plan approved and all final riders pending, including the independently owned F-X349 projection repair, final reader sweeps and pinned executable, full integrated verification, Python/binding and risk union. AS_BUILT and SPRINT_TRACKER wait for actual final acceptance. No projection loss is waived or final oracle claimed.

## Exact special-character local guard

The implementation adds `markdown_code_special_characters_keep_exact_written_text` in the same regression entrypoint to observe the already approved Approach6 characters directly. The old body and sweeps intentionally ignore whitespace, so they cannot establish an ordinary code positional tab's exact written byte. This guard asserts raw Markdown for positional tabs, soft hyphens, the ASCII no-break-hyphen rendering, literal-tab and literal U+2011 controls, a plain positional tab, and a literal U+2011 inside a complex code-field result. No output behavior is added or changed. The literal field case guards the existing distinction before F-X349 repairs the separately owned special-character projection.

Require an actual claim-Base RED and fixed GREEN for this guard, plus M16 removing only positional-tab handling and M17 removing only soft-hyphen handling. The original4618-case body remains byte-identical to the reviewed e763f9af block, so its actual predecessor and thirteen body-mutant observations retain their exact test applicability. The new guard supplements them. The local provider checkpoint also requires this guard and these two mutations, while all final riders and the F-X349 acceptance remain pending.

## Observed implementation source and local semantic evidence

Claim Base6ed1d078 has F-X335 product9bb2300a. The original e763f9af body is byte-identical after the extra guard and the one insertion-blank-line formatting correction. Actual original-body predecessor RED is6controls passed and1failed,1546of4618cases. Fixed b6398b97 passes all7focused tests. The new exact-character guard then has its own actual claim-Base RED and fixed8-test GREEN. Its first two setup attempts failed compilation, first from a rustfmt filename header and then from a missing mutable Document binding. They executed no tests and are explicitly invalid RED evidence. Corrected attempt3 is recorded in EXACT-RED-GREEN-3.json.

All thirteen original body mutants actually fail their assertions on b639 composition, with M4 separately the actual predecessor and no M9 artifact. New M16 and M17 each compile and fail the exact-character guard after its fixed control passes. Both mutant campaigns restore source b639 exactly. Source/input/log receipts are in `/private/tmp/s961-f337-codex-impl-mutants`, `/private/tmp/s961-f337-codex-exact-mutants-2` and `/private/tmp/s961-f337-codex-impl-logs`.

Current-provider sweeps use the same optimized semantic profile for Base, revision1 and fixed, with no timing or native claim. All47child commands exit0, and the sources restore b639/libca7. Fixed spacee has354396cases and0failures in both readers. Spaces has202512cases and14144raw failures, spacer300000cases and9703raw failures, all and only the explicitly marked complex-code-field hyphen projection omissions owned by F-X349. Original raw expectations are retained unchanged. Separate constructor metadata marks only those special-character positions, and both actual readers report0failures against the separately qualified expectations in all3fixed spaces. This is no waiver of F-X349, no tab-preservation proof and no final raw-zero claim.

Every Base and revision1 sweep reproduces the declared RED counts. Exact fixed-versus-Base Markdown differences are143572/199844/255968 in e/s/r. Fixed-versus-current-revision1 differences are0/199700/243677. VERIFIED.json under `/private/tmp/s961-f337-codex-current-spaces` authenticates all command and reader logs, original inputs, metadata and restoration. Local scoped controls, clippy, CLI, sample/hash observations and independent microscope remain pending at this freeze. All final rider debt remains unchanged.


## Preparation checkpoint

The scoped gate is complete on the independently reviewed product/test/HLD inputs. HTML15/9/1, library26, regression45, strict all-target all-feature changed-crate Clippy, formatting, prose and adapters pass. The unchanged checker reports49entries match, and all7Markdown samples equal the predecessor. Initial CLI128/1 from the separately registered F356 scheduling race remains recorded, followed by actual isolated1 and full129passing reruns. Initial sandbox-denied hash setup remains recorded separately from the authorized unchanged retry. SCOPED-CONSOLIDATED.json retains all12actual command outcomes and labels its after-execution reconstruction honestly.

Independent microscope pass1 reports0D0S1N, solely the HLD12 citation. That exact citation is corrected, and pass2 reports0D0S0N with unchanged product, regression and HLD bytes. Reports remain feature-local. Their eight additional exact complex-field challenges pass and carry source/log/artifact identities. No semantic change followed review. The local checklist ticks record those actual local observations and this labelled preparation commit, not final sprint acceptance.

This prepares the approved LOCAL provider checkpoint for F-X349. Keep the plan approved. Final raw reader sweeps after the F-X349 projection repair, pinned executable and independent cmark binding, full integrated verification, actual Python/binding, native Word session and the consolidated risk/CI/compatibility union remain pending. No AS_BUILT or SPRINT_TRACKER entry is authorized before actual final qualification. Literal initial failures, invalid setup attempts and projection losses remain disclosed.
