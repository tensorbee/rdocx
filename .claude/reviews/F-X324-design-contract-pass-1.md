# F-X324, design contract, pass 1

**Reviewed**: `F-X324-design.md` draft revision 1 (sha256 fdba60f5fe767ff6db1800b854b91e0745b145dff062ca8353c743366710bf52, 189 lines), with its prototype `proto/f324-fix.diff` (fdf3f552), `proto/f324-Cargo.lock.diff` (5a05825f), `proto/f324-test.fmt.diff` (c8f2d329), mutants N1 to N5 and their logs. Every artifact hash in `logs/artifact-sha256.txt` verified. Source read at canonical `sprint/s96.1` 8af7366b.
**Reviewer**: independent design contract reviewer, not the drafter
**Verdict**: 0 defects, 1 smell, 4 nitpicks

## Pin check

The draft pins f9618d84. `git diff --stat f9618d84 8af7366b -- crates Cargo.lock Cargo.toml scripts` is empty, so every cited source line (`crates/rdocx-cli/src/commands.rs`, `crates/rdocx-html/src/markdown.rs`, `crates/rdocx-html/src/lib.rs`, `crates/rdocx-cli/Cargo.toml`, `crates/rdocx-cli/tests/integration.rs`, `Cargo.lock`) is unchanged. Between the pin and canonical only tracker and backlog text moved. `docs/hld/14-development-backlog.md:9490-9498` (F-X324) is unchanged. The F-X324 to F-X327 intake section moved from `docs/sprints/CURRENT_SPRINT.md:339-341` to `:346-348`, after the F-X320, F-X328 and F-X329 intake. None of F-X320 (`document.rs` story editor), F-X328 (rpptx tests) or F-X329 (`crates/rdocx/src/template.rs`) is registered against `push_markdown_stories`, `markdown.rs` or the CLI manifest, so the draft's overlap statement still holds.

## Defects

None.

## Smells

### S1, the pipe-table finding has no stable question ID or disposition, and it misses two variants of the same shared gap
`F-X324-design.md:182`, `crates/rdocx-html/src/markdown.rs:459-464`, `crates/rdocx-html/src/markdown.rs:686-691`

The draft records the GFM table finding under "Findings outside scope" as "logged for the INT, not repaired". `.claude/WORKFLOW.md`, "Acceptance contracts and composition checks", requires every unresolved decision to carry a stable sprint-wide ID and to appear in the consolidated question round. The user has also asked for logged findings to be fixed in this sprint. As written the finding has no Q-ID, no recommendation and no owner, so it can be lost at approval.

The finding is also narrower than the actual gap. I reproduced two further variants with the workspace's own pinned CommonMark parser, `pulldown-cmark` 0.13.6 (`crates/rdocx/Cargo.toml:43`), with tables enabled, in an untracked probe on a `git archive` export of 8af7366b:

- A colon-led delimiter row. The body writer emits `"c|d  \n:-|-:\n\n"` for `c|d`, `<w:br/>`, `:-|-:` (`Document::to_markdown`, observed). It renders as a table with aligned columns, under pulldown-cmark and under pandoc 3.11 alike. `escape_block_starts` escapes a leading `-` but not a leading `:` or `|` (`markdown.rs:464`).
- A lone carriage return. `<w:t>safe&#13;# heading&#13;- item</w:t>` reaches the body writer as `"safe\r# heading\r- item\r..."` (observed). `escape_block_starts` splits on `\n` only (`markdown.rs:460`), so `#` and `-` after the CR stay raw. pulldown-cmark, following CommonMark's definition of a line ending, renders `<p>safe</p><h1>heading</h1><ul><li>item</li></ul>`. pandoc 3.11 happens to swallow the CR, which is why pandoc alone does not show it. Story text carries the same character, because `CT_R::content_text` passes `w:t` text through unchanged (`crates/rdocx-oxml/src/text.rs:10009`). The chart title writer already strips `\r` (`markdown.rs:1229`), which shows the codebase knows the character is hazardous.

Neither variant injects an HTML element, because `<` is always escaped, so this is a fidelity defect, not a script-injection defect. Both exist in the body and in stories alike, so the F-X324 helper, which composes the body writer's two steps, is correct to inherit them rather than patch them locally.

Repair: add an open question such as Q-F324-3 to the plan's Open questions table, carrying the ruling below and the evidence above. No product evidence needs rerunning.

## Nitpicks

- `F-X324-design.md:94`, the planned fixture uses 8 of the 15 probed lines. Adding `> quote`, `+ plus`, `===`, `~~strike~~`, `_under_`, `back\slash` and `![img](x)` to `LINES` costs nothing and makes A1's body agreement pin every character of `push_escaped` (`markdown.rs:687`) and every block marker of `escape_block_starts` (`markdown.rs:464`). Today `\`, `]` alone, `>`, `+` and `=` are pinned only by construction.
- `F-X324-design.md:110-119`, the double-escape trap has no named mutant. Escaping is not idempotent (`*` gives `\*`, then `\\\*`). Escaping in both `converted_story_parts` and `push_markdown_stories`, or composing `escape_block_starts` before `push_escaped` (`# heading` gives `\# heading`, then `\\# heading`), are both plausible wrong implementations. A1's exact equality on `\*bold\*` and `\# heading` rejects both by construction (not run here). Name one of them as N6 in C1 so the rejection is on the record.
- `F-X324-design.md:123-129`, rejected alternatives omit two the INT asked about. Moving the story assembly into `rdocx-html` needs the same new edge and a larger public signature carrying the CLI's label layout. Building an `rdocx_html::HtmlInput` and calling the public `rdocx_html::to_markdown` (`crates/rdocx-html/src/lib.rs:126`) also needs the same edge, plus a synthetic `CT_Document` per conversion. One line each.
- `F-X324-design.md:9`, `:88`, the intake citation `docs/sprints/CURRENT_SPRINT.md:339-341` is now `:346-348` at 8af7366b. Correct at the pin, so re-pin by content at the claim Base as the plan already says.

## Rulings on the INT's questions

### Is the new helper the smallest correct reuse?

Yes. `escape_markdown_text` is a six-line composition of two existing private steps in the order the body writer applies them. For one unmarked piece, `render_inline_segment` (`markdown.rs:868-893`) only regroups edge whitespace. `push_inline_segment` then applies `escape_block_starts` (`markdown.rs:631-632`), and `emit_chart_table` already composes the same two steps (`markdown.rs:1220-1233`). Against the alternatives:

- A CLI-local escaper is a second escaper, which the backlog forbids, and it would drift.
- A throwaway `Document` per story text costs a document per conversion and changes break rendering from soft to hard.
- Building `HtmlInput` for `rdocx_html::to_markdown` still needs the new edge and builds a synthetic `CT_Document`.
- Moving the assembly into `rdocx-html` still needs the edge and publishes a wider, CLI-shaped signature.

CLAUDE.md's structural rules are met. There is no new trait, generic, module, file or flag. The function is not a forwarding wrapper, because it fixes the order of two steps that every caller would otherwise have to repeat. It reduces the cases a reader must consider, since there is one escaping rule for Markdown text in the workspace.

### Is `#[doc(hidden)] pub` right?

Yes. Approve Q-F324-1 option A. The workspace already uses this pattern for a cross-crate internal bridge, `rdocx_oxml::properties::protected_source_residual` (`crates/rdocx-oxml/src/properties.rs:672-683`). The pinned release tool, cargo-semver-checks 0.51.0 (`scripts/sprint_workflow.py:1098-1105`), does not treat hidden items as public API. Hiding it is also what keeps the S1 follow-up cheap: that fix will change the escaping set, and a documented `pub` would turn that into a contract change. The family moves to 0.18.0 under F-X321 in any case, so even the additive item carries no Semver risk.

### The new dependency edge

Approve Q-F324-2. `rdocx-cli -> rdocx-html` stays inside the `rdocx-*` family and is acyclic. It is allowed by `docs/hld/03-architecture.md`, "The dependency rule". It is already transitive through `rdocx` (`crates/rdocx/Cargo.toml:46`). The workspace dependency carries a version (`Cargo.toml:77`), and the publication order already puts `rdocx-html` before `rdocx-cli` (`docs/hld/15-build-and-toolchain.md:557`). The lock line is required, as `logs/f324-locked-check.log` shows.

### Does the escaping equal the body writer's on every input?

Yes, for every plain-text input. Both paths apply `push_escaped` per character and then `escape_block_starts` per `\n`-separated line. A story line break arrives as `\n` (`crates/rdocx-oxml/src/text.rs:10011`, `:10020`), and a body break arrives as `LINE_BREAK` (`markdown.rs:487`), which also ends in `\n`. The remaining gaps, a lone `\r` and a leading `|` or `:`, are shared by both paths, as S1 shows.

N5 is a real discriminator. Escaping inside the shared `converted_story_parts` puts Markdown backslashes into HTML, and the A6 assertion `<p>*bold*</p>` plus the A5 HTML assertion catch it (`logs/f324-N5.log`, 2 RED). The double-escape trap is rejected by A1's exact equality, as the second nitpick says. N1 to N4 are each RED in the new test (`logs/f324-N1.log` to `f324-N4.log`), and N2 and N4 also turn A5 RED. `text_views_read_every_story_after_the_body` stays GREEN under all five.

### The pipe followed by `|-|-|`

Ruling: a real defect, not acceptable output. It belongs to a separate S96.1 story, not to F-X324.

- **Defect.** Document text silently becomes a table structure, and the text's line order and content change meaning. The colon-led and lone-CR variants in S1 belong to the same class.
- **Not F-X324.** F-X324's contract is that stories are escaped exactly as the body writer escapes, and that body Markdown is unchanged (`F-X324-design.md:77`). The fix belongs in `escape_block_starts` or `push_escaped`. It changes Python and WASM `to_markdown` body output, the body Markdown contract in `docs/hld/10-bindings-spec.md`, and `rdocx-html`'s own tests. That is a different consumer set and needs its own evidence. Folding it in would also delay an approval-ready S story.
- **Same sprint.** Because F-X324 routes stories through the shared helper, a fix landing in `escape_block_starts` after F-X324 reaches stories automatically. F-X324's A1 lines never start with `|` or `:` and contain no `\r`, so neither story's expectations move.
- **Recommendation.** The INT asks the user to register one S96.1 F-ID, for example "Keep pipes and carriage returns in converted Markdown text from forming tables and blocks". It would depend on F-X324, land before the F-X321 claim, and cover the body and stories with predecessor RED for all three variants.

## Not found

- **correctness**: the composition order, trimming before escaping, the empty-item skip and the unchanged kind label all hold. An `&`-bearing part name (OPC allows `&` and `;`) renders as entity text, never as markup.
- **contract**: every promised operation has an entry point and an A-ID. The HLD 10 sentence and the README sentence are named. The one moved expectation, `crates/rdocx-cli/tests/integration.rs:795`, is the only one (`logs/f324-proto-planned-full.log`, 128 passed).
- **panics**: the helper has no indexing or unwrap. `escape_block_starts` slices at byte offsets that are ASCII-space or ASCII-digit counts.
- **tests**: predecessor RED is real (`logs/f324-base-planned-full.log`, 127 passed and 1 failed, the new test), and fixed GREEN is real.
- **structure**: covered above.
- **hash harness**: the harness never runs CLI Markdown (`scripts/hash_harness.py:30-48`), and the sample stories contain no escapable character.
- **consumers**: `grep -rln "converted_story_parts\|push_markdown_stories" crates` returns only `crates/rdocx-cli/src/commands.rs`. Python and WASM `to_markdown` write the body only (`crates/rdocx-py/src/document.rs:13705`, `crates/rdocx-wasm/src/lib.rs:103`).

## Evidence and cleanup

Probe: untracked `crates/rdocx/tests/zz_review_probe.rs` in a `git archive` export of 8af7366b at `/private/tmp/s961-f324-327-cp1-export`, own target `/private/tmp/s961-f324-327-cp1-target`, toolchain 1.97.1, `--locked --offline --jobs 2`, `RUST_MIN_STACK=8388608`, oracle bin first on PATH. The observed outputs are quoted in S1. Both paths were removed with `rm -r` after the run.

Verdict: revise
