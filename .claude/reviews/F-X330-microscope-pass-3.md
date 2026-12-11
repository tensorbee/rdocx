# F-X330, all aspects, pass 3

**Reviewed**: the uncommitted worker diff in `rdocx-s961-f-x330-claude`, branch `work/f-x330-claude`, claim Base e57d313a. It covers the same 6 files as pass 2. `git diff` in the worker hashes to c0580662...04fcee, equal to custody `pass3/F-X330-pass3.diff`, at the start of this pass, after the restart, and at the end. `markdown.rs` is cba56df8, `regression_test.rs` 715ca0af and HLD 10 4735d5a0. Since pass 2, the product delta is `pass3/markdown.pass2-to-pass3.diff`, 46 lines. The contract is plan revision 4 with INT clarification 1 (159ecec5) and INT clarification 2 (4fb6b9a4). Per the brief, a new finding counts only if it changes rendered output or breaks a stated rule.

**Verdict**: 0 defects, 0 smells, 1 nitpick

Line numbers below are in the worker tree.

## How this pass ran

Two exports of e57d313a under `/private/tmp/s961-f330-mx3-*`. One had the pass 3 diff (cba56df8) and one the pass 2 diff (4065790b). Each had its own target, never the writer's. Toolchain 1.97.1, `--locked --offline --jobs 2`, the custody `env.sh`. A throwaway probe example in each export wrote documents through `OpcPackage` and `Document::to_markdown`. It recorded pulldown-cmark 0.13.6's blocks and code spans under the importer's options.

For a second parser, the official cmark-gfm C library was used through the `cmarkgfm` Python binding 2025.10.22, run with `markdown_to_html_with_extensions` and only the `table` and `strikethrough` extensions. It ran in a scratch virtualenv. No pinned cmark-gfm binary is on this machine, so this second parser is an independent check, not the HLD 12 pin. While fetching it, `pip download` dropped three wheel files into the canonical repository root. They were moved to scratch at once, before any other step. The canonical tree's status was then clean, and they are removed with the rest of the scratch.

The machine restarted during the gate run. `/private/tmp` survived but processes did not. The export's `markdown.rs` was left as mutant Q2. It was restored from the saved copy and verified as cba56df8, and every gate after that point was rerun on the restored source.

Rerun in this pass on the pass 3 export:

- New body test, 5 passed with the `fx203_markdown` controls, before the restart and again after the restore. `rdocx-html` gave 15, 9 and 1 passed. `rdocx --lib -- markdown fx217 roundtrip fx281_chart` gave 26 passed. The regression controls gave 42 passed. The CLI binary gave 129 passed.
- `cargo fmt --all --check` and `cargo clippy -p rdocx-html -p rdocx -p rdocx-cli --all-targets --all-features -- -D warnings` were run on the restored source with the probe removed. Results are under Gate results.
- `generate_all_samples`, `hash_harness.py --check` and `prose_check.py`. Results are under Gate results.

## Claims checked

**S1 of pass 2, code spans.** The code-span corpus held 3000 cases in all six contexts. Each case was a paragraph `p `, an `HTMLCode` run, then ` q`. Each code run was random text over `a`, `b`, one, two and four spaces, tab, CR, LF, CRLF, a blank line, one and two backticks, `#`, `- `, `1. `, `|`, `|-|-|`, `&lt;`, `\`, `> `, `===` and `*`. The expected code text applies CommonMark's rule to the text as held. Each line ending becomes a space. Then one space is stripped from each side when both ends are spaces and the text is not all spaces, after the writer's own padding decision.

- On pass 3, **all 3000 render to exactly that text under both pulldown-cmark and cmark-gfm**, with one code span each and no extra block. That covers edge padding, backtick-only and backtick-edged text, longer backtick fences, all-space text, and line endings at the edges.
- On pass 2 the same corpus had 1284 cases that broke, rendered a backslash, or differed between the two parsers.
- In plain paragraphs, comparing pass 2 with pass 3, the only changes are these:
  - 90 spans broken by a blank line are now whole.
  - 23 visible backslashes are gone.
  - 30 cases where pulldown-cmark rendered a CRLF inside a code span as two spaces now render one, as cmark-gfm does.
- So the change is rendering-neutral where pass 2 was already right. Where it is not neutral, the output moves to the document text, and the two parsers now agree.
- `CODEPARA`, `HEADCODE` and `CELLCODE` pin a mixed CR, LF and CRLF code run in a paragraph, a heading and a cell. K35, which removes the replacement, is RED on all three.

**S2 of pass 2, field gathering.** `FIELDSPLIT`, `FIELDHASH` and the control `FIELDGAP` (`regression_test.rs:404314-404316`) give `x \&lt; y`, `x \&#60; y` and `x &l t;`. The custody logs show K36 (my P1), K37 (my P2) and K38 (skipping whitespace-only segments) RED on exactly those legs.

**N1 of pass 2, the two removed conditions.** A 2500-document corpus without code runs was dumped from both builds with the same seed. It mixes every TOKEN, tabs, breaks, page breaks, bold, symbols, multi-run fields, `fldSimple`, hyperlinks and comment references in all six contexts. The pass 2 and pass 3 output is **byte-identical**, so neither removal changed any output. That agrees with the argument:
- `opens_block` returns `false` for text that does not end in a line ending (`escape_open_indent`, `markdown.rs:591`).
- `escape_line_start` always escapes a leading `#`, so the `#` run in `heading_line` always follows other text (`:657-660`).
- K18 and K29, re-targeted, are RED.

**N2 of pass 2.** `HEADTABHASH` pins `# Issue\t\#`, and K39 (my P3) is RED.

**Structure under cmark-gfm.** The two pass 3 corpora were also read with cmark-gfm: 2500 documents without code and 2500 with code runs mixed in. Neither formed a disallowed block. That rules out a heading outside heading contexts, a list or item beyond the one item, a block quote outside quote contexts, a `pre` block and a table outside cells.

**Mutants.** `pass3/mutants/mutants.log` records 39 restores to cba56df8 and every K RED in the body test or, for K31, the chart test. My own code-span mutants, applied to cba56df8:
- Q2, which writes CRLF as two spaces, is RED in the body test.
- Q1, which decides the padding after the replacement instead of on the held text, passes the gate. It is the nitpick below.

**HLD 10.** The added sentence (`docs/hld/10-bindings-spec.md:5267-5269`) matches the code: a code span writes each line ending as one space, and the `<br>` rule applies outside code spans.

## Defects

None.

## Smells

None.

## Nitpicks

- `crates/rdocx-html/src/markdown.rs:1037-1047`, the claim that the padding is decided on the held text is correct but not pinned. Mutant Q1 moves the replacement above the padding decision. It passes the body test, `rdocx-html`, `rdocx --lib` and the CLI binary, and changes the rendered code text in 222 of the 3000 corpus cases under both parsers. For example, a code run `     b` followed by two LFs renders `     b  ` instead of `    b `. The shipped order keeps the predecessor's rendering of the same held text, which is what the code comment and INT clarification 2 promise, so this is a test gap only. A code run holding a line feed, `a` and a space would pin it.

## Gate results

All on the restored pass 3 source, cba56df8, with the probe removed. The body test gave 5 passed. `cargo fmt --all --check` was clean. Strict clippy on `rdocx-html`, `rdocx` and `rdocx-cli` with all targets and features was clean. `generate_all_samples` ran, and all 7 `.md` files are byte-identical to custody `samples-pred/`. They hold no code span. `hash_harness.py --check` reported 49 entries match. `prose_check.py` on HLD 10 reported 0 violations. The CLI binary gave 129, the regression controls 42, `rdocx --lib` 26 and `rdocx-html` 15, 9 and 1, all before the restart on the same source.

## Not found

- **correctness**: no new block or reference misreading. The pass 1 and pass 2 closures hold, because the no-code corpus is byte-identical to pass 2, which pass 2 reviewed.
- **contract**: INT clarification 2's four points are implemented. Code-span line endings become one space, field gathering has legs, the HLD impact item for the "CLIs" sentence is recorded as met, and the `Quote` leading tab stays `&#9;`.
- **panics**: the delta adds one `replace` on owned text and removes two conditions. No slicing, `unwrap` or `expect` was added.
- **structure**: no new helper, trait or file. The removed conditions are explained in doc comments.
