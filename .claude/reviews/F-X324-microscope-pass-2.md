# F-X324, microscope, pass 2

**Reviewed**: the uncommitted `--working` diff of
`/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x324-claude` on
`work/f-x324-claude` over claim Base 477c34d3. 8 files, 173 insertions and 6
deletions. `git diff | shasum -a 256` is
3ab4e3a1952d7d0d0c45d0b541178306eb686e0cfe3c30e0b4db60370327882e, equal to the
custody `files/F-X324-worker.diff`. Against pass 1's
`files/F-X324-worker.r1.diff` (e96bd0f8) only three files changed:
`crates/rdocx-cli/tests/integration.rs` (+7), `crates/rdocx-cli/README.md`
(wording) and `docs/hld/10-bindings-spec.md` (line breaks). The product files
`commands.rs`, `markdown.rs`, `lib.rs`, the CLI `Cargo.toml` and `Cargo.lock`
are byte-equal to pass 1 and to the custody `mutants/*.fixed.rs`.
**Verdict**: 0 defects, 0 smells, 1 nitpick

## How it was checked

- Own export `/private/tmp/s961-f324-mic2-src` (Base archive plus the custody
  diff, every changed file `cmp`-equal to the worker tree), own target,
  toolchain 1.97.1, `--locked --offline --jobs 2`.
- Fixed source, `cargo test -p rdocx-cli --test integration`: 128 passed.
- N1 to N6 and the writer's N11 rerun from the custody mutant files. Two more
  mutants of the S1 class written here, N11b (pass 1's own N11 text, escape
  every untrimmed text and trim the result) and N12 (escape
  `text.trim_end()`, then trim the start). Every mutated file was restored and
  `cmp`-checked, and the export ended byte-equal to the custody fixed files.

## Pass 1 findings

### S1, closed
`crates/rdocx-cli/tests/integration.rs:847-852`, `:914`

A story-only paragraph `    # four space heading` (four leading spaces, `w:t`
with `xml:space="preserve"`) follows the `safe` and `# second line`
paragraph, and the expected list gains `\# four space heading` after
`escaped[..LINES.len()]`, so it lands in both story sections and not in the
body. The comment is accurate. The pass 1 probe showed the body writer keeps
such a line as `    # four space heading`, an indented code block. Under
every trim-order mutant the new test fails at the Markdown equality
(`integration.rs:920`), and the writer's `logs/r2-mutant-N11.log` left side
shows the raw `# four space heading` against the expected
`\# four space heading`.

### Nitpick 1, addressed in part, retained
`docs/hld/10-bindings-spec.md:4677`

A whitespace-normalized comparison of the pass 1 and pass 2 added HLD lines
is equal, so the change is line breaks only. The inserted lines now wrap at 67
to 70 columns, but the paragraph still ends a line at "They print one stderr"
(53 columns) because the untouched line 4678 was not rewrapped. Before
F-X324 that line was 75 columns. Taste only. It may remain.

### Nitpick 2, closed
`crates/rdocx-cli/README.md:193-195`

The README now says "the same Markdown escaping as the document body". It
agrees with the HLD 10 sentence (`docs/hld/10-bindings-spec.md:4674-4676`)
and with the code (`crates/rdocx-cli/src/commands.rs:396`, `:400`).

### Nitpick 3, routed
`crates/rdocx-html/src/markdown.rs:700-705`

Not changed, routed by the INT to F-X330 according to
`files/F-X324-progress.md:106`. The F-X330 backlog entry
(`docs/hld/14-development-backlog.md:9550`) still names only carriage returns
and table delimiter rows, so the routing is not yet recorded in the tracker.
That is tracker work outside this diff and is not counted here.

## Mutants

| Mutant | Change | Result here | Writer `logs/r2-*` |
|---|---|---|---|
| N1 | Part name raw | RED new test (`:920`) | RED new test |
| N2 | Story text raw | RED new test and A5 (`:793`) | Same |
| N3 | Helper without `escape_block_starts` | RED new test | Same |
| N4 | Helper without `push_escaped` | RED new test and A5 | Same |
| N5 | Escape moved into `converted_story_parts` | RED new test HTML (`:931`) and A5 HTML (`:798`) | Same |
| N6 | Escape in both places | RED new test and A5 | Same |
| N11 | Writer's escape before trim (`mutants/commands.N11.rs`) | RED new test | Same |
| N11b | Pass 1's escape before trim text | RED new test | Not run |
| N12 | Escape the end-trimmed text, then trim the start | RED new test | Not run |

`text_views_read_every_story_after_the_body` stays GREEN under all nine. The
writer's N11 file has sha256 39f0c00e, which is the value the hand-off quotes.
`mutants/N11.diff` itself has sha256 c84e1065.

## New issues

None. The seven added test lines are rustfmt-clean (`logs/r2-fmt.log`), clippy
is clean (`logs/r2-clippy.log`) and the writer's hash harness reports 49
entries matching (`logs/r2-hash-harness.log`). No product file changed since
pass 1, so the pass 1 security, body, public API, lock and Semver results
still apply unchanged.

## Not found

- **correctness**, **contract**, **panics**, **ooxml**, **structure**: no
  change since pass 1, nothing found.
- **tests**: the S1 gap is closed. All 9 mutants tried are RED in the
  new test. The pass 1 mutants N7 to N10 hit product code that did not change
  and assertions that did not move, so their pass 1 RED results still hold.
