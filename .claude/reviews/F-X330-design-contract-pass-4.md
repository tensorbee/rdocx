# F-X330, design contract, pass 4

**Reviewed**: `F-X330-design.md` draft revision 4 (sha256 584fd046b6a91c2e72a8c19cf4f58db8a9804a62efcdd15d2bf611dc6b8063ce), compared with revision 3 (`f330/r4/F-X330-design.rev3.md`). Also reviewed:
- the prototype `f330/r4/proto/markdown.f330r4.rs` (2630457f), diffed against revision 3's `markdown.f330r3.rs`
- the test diffs `f330r4-body-test.diff` and `f330r4-cli-test.diff`
- mutants K1 to K20 and the logs under `f330/r4/logs/`

Every hash in `f330/r4/logs/artifact-sha256.txt` verified. Source read at canonical `sprint/s96.1` b557f220.
**Reviewer**: independent design contract reviewer, not the drafter
**Verdict**: 0 defects, 0 smells, 2 nitpicks

## Pin check

Revision 4 pins 7b318d85 and ran on canonical directly. Between 7b318d85 and b557f220 the source changes are F-X327's `crates/rdocx/src/field.rs` and its new test in `crates/rdocx/tests/regression_test.rs`. At b557f220:
- `crates/rdocx-html/src/markdown.rs` is e9cfebf4 and `lib.rs` is 6ddcab07, equal to `r4/proto/markdown.base.rs` and `lib.base.rs`.
- Both custody test diffs still apply to the b557f220 test files.
- `cargo fmt --all --check` passes with them applied and the fixed `markdown.rs` in place.

## Independent evidence

I used a `git archive` export of b557f220 at `/private/tmp/s961-f330-cp4-export`, with its own target `/private/tmp/s961-f330-cp4-target`. The setup was toolchain 1.97.1, `--locked --offline --jobs 2`, `RUST_MIN_STACK=8388608`, and the oracle bin first on PATH. One probe was compiled against canonical `markdown.rs` (predecessor) and against `markdown.f330r4.rs` (fix). Each case was written through `Document::to_markdown` and read with the pinned pulldown-cmark 0.13.6 under the importer's options. Document `&` was XML-escaped, so the writer saw literal characters.

**Lists, quotes and indentation.** Every case was RED on the predecessor and GREEN on the fix.

| Case | Predecessor | Fix |
|---|---|---|
| bullet item `a`, page break, `    code` | item p, hr, CODE | `&#32;   code`, item p, hr, p |
| numbered item, same | CODE | p |
| numbered item `a`, page break, tab, `code` | p (tab compresses to 1 column after `1. `) | `&#9;code`, p |
| nested bullet (level 1), same | CODE | p |
| nested numbered (level 1), same | CODE | p |
| nested numbered (level 1), `a&#10;&#10;    code` | CODE | p |
| doubly nested numbered (level 2), page break, `    code` | CODE | p |
| numbered item, two breaks, `    `, hyperlink | CODE | `&#32;   [link](...)`, p |
| nested numbered, two breaks, `    `, hyperlink | CODE | p |
| `Quote` paragraph, page break, `    code` | quote p, hr, CODE | quote p, hr, p |
| `Quote` bullet item, page break, `    code` | item, quote p, hr, CODE | item, quote p, hr, p |
| bullet item whose first line is a tab, numbered item whose first line is four spaces | `- x`, `1. x` | unchanged, items |

**References.** Each case was decoded on the predecessor, or rendered literally where the predecessor was already literal, and rendered literally on the fix.

| Case | Fix writes |
|---|---|
| `&l` then hyperlink `t;` | `\&l[t;](...)` |
| hyperlink `&l` then `t;` | `[\&l](...)t;` |
| `&` then a complex field nested in a complex field, inner result `lt;` | `\&lt;` |
| complex field result `&l`, an empty nested field, `t;` | `\&lt;` |
| complex field result `&`, then a second complex field result `lt;` | `\&lt;` |
| complex field result `&l` plain and `t;` bold (two display segments) | `\&l**t;**` |
| `&l`, image-less drawing, `t;` | `\&lt;` |
| `&l`, deleted run, `t;` (accepted view joins them) | `\&lt;` |
| `&l`, inserted run `t`, `;` | `\&lt;` |
| `&l`, tab, `t;` | `&l\tt;`, unescaped and literal |
| `&l`, soft hyphen, `t;` | `&l\u{ad}t;`, unescaped and literal |
| `&l`, non-breaking hyphen, `t;` | `&l‑t;`, unescaped and literal |
| `&l`, hidden (`w:vanish`) run ` `, `t;` | `&l t;`, unescaped and literal. The writer writes hidden text, and the lookahead agrees |
| `&l` then bold `t;` | `\&l**t;**` |
| `&l` then `HTMLCode` `t;` | ``\&l`t;` `` |

The drafter's logs agree with what I observed:
- The body test is RED on the predecessor (4 passed, 1 failed) and GREEN on the fix (5 passed).
- The CLI test is RED on the predecessor (128 passed, 1 failed) and GREEN on the fix (129 passed).
- `rdocx-html` gives 15, 8 and 1 passed.
- All seven sample `.md` files are identical, and the hash harness reports 49 entries matching.
- Every mutant, K1 to K20, fails the body test. K18, K19 and K20 fail it only, which is consistent with their body-only legs.

I did not rerun the mutants.

## Pass 3 findings

| Pass 3 finding | Status | Evidence |
|---|---|---|
| D1, list-item page break and whitespace-before-hyperlink still code, page break regressed | Closed | `push_inline_segment` uses `opens` only for the first segment and `opens_block(out)` after it. `escape_open_indent` uses `(start == 0 && opens) \|\| (start > 0 && opens_block(..))`. A16 pins both list legs and K18 restores the gating. The probe above closes numbered, nested, doubly nested and quoted list shapes too |
| S1, the lookahead terminated at content that writes nothing, and at complex fields | Closed | `reference_text` returns what each item writes. The field arm judges `&` with its later segments and the following content through `reference_ahead`. A17 pins the five pass 3 cases plus `FIELDBEFORE`, K19 and K20 restore the old behaviour, and the residual sentence is removed |
| Nitpick, readiness and pin | Closed | Re-pinned to 7b318d85. F-X324 is done at 3db45a63, and F-X332 is named |

## Defects

None.

## Smells

None.

## Nitpicks

- `F-X330-design.md:261`, the body test is placed "directly after `fx203_markdown_nonempty_table_ends_the_previous_list` (`:403781-403790`)". Since F-X327 added its test at b557f220, that function starts at `crates/rdocx/tests/regression_test.rs:404128`. The diff still applies, so re-pin by name at the claim Base, as the plan's re-pin rule already says.
- `f330/r4/logs/fix-fmt.log` records a rustfmt diff in the body test from the run copy. The named custody diffs are rustfmt-clean, which I confirmed by applying them to b557f220. Add a final `fmt` log, or a sentence, so the custody record does not show a failing format check against clean artifacts.

## Rulings on the INT's questions

### 1. Are D1 and S1 closed?

Yes. The probe covers bullet and numbered items, nesting at levels 1 and 2, a page break and whitespace before a hyperlink inside items, and a quote-styled paragraph and a quote-styled list item with a page break. Every shape that read as code on the predecessor reads as a paragraph on the fix.

An item whose first line starts with a tab or with four spaces is trimmed before its marker, as on the predecessor, so it can never be code. Only edge whitespace is lost, which HTML collapses anyway. That is outside this story's block-structure contract, consistent with the trimmed heading line pass 1 accepted.

S1's five cases are closed, and so are the new shapes in the next answer.

### 2. Remaining lookahead gaps

None found:
- **A hyperlink start or end** inserts `[` or `](...)` in the output, so the lookahead can only over-escape there. It renders literally.
- **A field nested in a field** is covered, because `cached_display_segments` gives the same text to the writer and to the lookahead. A nested empty field joins its neighbours, and two adjacent fields are joined.
- **A tab, soft hyphen and non-breaking hyphen** each write a character that is not ASCII alphanumeric. A reference cannot span them in the output, the lookahead returns that same character, and no escape is written, correctly.
- **Deleted, inserted and hidden runs** follow the accepted view the writer reads, so the lookahead and the output agree.
- **Bold and code-span splits** only add delimiters in the output, so they can only over-escape.

### 3. Is the drawing over-escape harmless?

Yes. `reference_text` treats every drawing as writing nothing. An image-less drawing does write nothing, so the escape is needed and correct, as the probe shows. A drawing with an image writes `![alt](data:...)`, which breaks any reference, so the `\&` written before it is unnecessary. `\&` is a CommonMark backslash escape of ASCII punctuation and renders `&` in every context that `push_escaped` and `push_link_destination` write: text, link text, alt text, link destinations and GFM table cells. The writer never routes code-span or code-block text through those paths. Nothing is lost or changed in the rendered text.

### 4. Anything new

No new defect or smell. The `opens` and `opens_block` change only affects later segments. In headings and cells, `one_line` keeps the text on one line, and a reference written there renders the same character. The samples and harness are unchanged.

## Not found

- **correctness**: `reference_ahead` stops gathering at 32 characters, and its `Cow` borrowing adds no allocation for text items. The field arm builds its lookahead only for display text containing `&`. Slicing uses `char_indices` and `len_utf8`.
- **contract**: all new items are private, and A16 and A17 are mapped to tests and mutants.
- **panics**: none introduced.
- **hash harness**: unchanged.
- **prose**: revision 4 passes prose_check.

## Cleanup

The export and target were removed with `rm -r` after the runs.

Verdict: approve
