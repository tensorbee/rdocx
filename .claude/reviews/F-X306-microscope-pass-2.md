# F-X306, microscope, pass 2

**Reviewed**: behaviour commit cfcdd9eb on claim Base 2107127b, branch
`work/f-x306-claude`, against the pass 1 findings (0 defects, S1 to S3, N1 to
N5) and anything new it introduced. `git diff 2107127b cfcdd9eb -- crates docs`
hashes to 11b9e00f...dc35d, equal to custody `F-X306-behaviour.diff`. The
commit also tracks `.claude/reviews/F-X306-microscope-pass-1.md`, byte-equal to
the custody pass 1 review (29790eb7). The merge f58b5f6b and the INT ruling
fdf478de are out of scope and were read only to confirm that evidence run on
the composed tree applies to this commit's text.

**Method**: I exported Base plus the frozen pass 1 diff and the cfcdd9eb tree
under `/private/tmp/s961-f306-mic2-*` and diffed them. The interdiff is 6
files. The only product change is in `image.rs` (N4). Everything else is test
text and HLD prose. No build was needed, because every discriminating claim has
a log on identical text (see "Evidence applicability"). The exports were
removed afterwards.

**Verdict**: 0 defects, 0 smells, 1 nitpick

## Defects

None.

## Smells

None. Each pass 1 smell is resolved as follows.

### S1, resolved
`docs/hld/03-architecture.md:2151` to 2154 now says a warm miss may publish
retained final page `Arc`s again and that held results stay unchanged because
result pages are rewritten only through `Arc::make_mut`. I checked every page
writer. `engine.rs:6460` and `:8646` use `Arc::make_mut`, and
`annotate_undrawable_images` in `document.rs` touches only
`layout.diagnostics`, never pages. The statement is now accurate.

### S2, resolved
`crates/oxml-pdf/src/writer.rs:5062` to 5128. Each leg first asserts cross-mode
output equality (`:5075` for F-X305, the same for the logo) and its placement
count (7 and 9), then pushes a tuple. A single `assert_eq!(observed, expected)`
at `:5128` compares every leg. The Base RED in `logs/104` (default) and
`logs/105` (`--features parallel`) shows both legs on Base: F-X305
`(7, 5, 10, 0, 12, 8)` and logo `(9, 0, 9, 9, 0, 9, [0, 0, 0, 0])` in every
mode, against GREEN `(4, 2, 4, 0, 6, 5 or 6)` and
`(1, 0, 0, 0, 1, 1 or 8, [1, 1, 222, 6])`. These match the r4 Base tables,
including the 12 to 6 fall in `/Subtype /Image` objects. The test text in
`red-variant-r5-work-legs.patch` (fe6f52d5) differs from the committed test
only by one rustfmt line wrap. The patch removes no line.

### S3, resolved
`crates/rdocx/src/document.rs:98567` onward, five new legs, each with a mutant
that I read in `mutants/*.json` and whose failure I read in the logs.

- **Consumed failure on a populated slot** (`:98761`). A staging watcher shares
  the body owner `Arc`s, and the retained engine's restart rows show as `Weak`
  counts. After the owned mismatch they are all 0. E1 adds
  `std::mem::forget(origin)` on the mismatch arm and leaves `[.., 1, ..]`.
  This discriminates engine drop from document drop, because E1 still drops
  the consumed document and its completed cache.
- **Pre-input failure** (`:98784`). It removes the modelled font table while
  keeping its part name, so `extract_embedded_fonts` returns "font table is
  unmodeled". It asserts the exact error and an unchanged slot, then restores,
  and shows no new construction and page reuse. E2 moves the `take()` ahead of
  `build_layout_input` and leaves the slot `None`.
- **Alias change** (`:98835`). It embeds Liberation Mono under one family,
  then aliases the run family to it after a warm layout. It asserts that the
  aliased output differs from the unaliased output and equals a cold layout.
  E3 weakens the embedded-source equality in `oxml-layout/src/font.rs` and
  makes the warm result differ from cold. This shows the leg reaches the
  shared context check through the retained engine.
- **Empty caller-font route** (`:98856`). `to_pdf_with_diagnostics(&[], ..)`
  equals cold, publishes the shared result (one invocation, then a hit),
  constructs nothing and reuses page 0. E4 routes empty `BundledOnly` fonts
  to the owned path and gives 2 invocations.
- **Nonconsuming failed staging** (`:98877`).
  `try_replace_all_expected` mismatch leaves the completed `Arc` and the slot
  unchanged. E5 takes the origin in that path and leaves `None`.

## Nitpicks

- `RUNS.json:550` still records `M7-no-filter-range` as "killed" from the pre-
  composition run, while `RUNS.json:823` records the same id as "survived:
  equivalent mutant". The recorded spec (`filter > 4 && filter == 0`) can never
  be true, and `unfilter_png_row` already refuses filters above 4, so it is
  equivalent. The first run's spec was passed on the `mutate.py` command line
  and is not recorded, so its "killed" cannot be reproduced. The entry at
  `:550` should say it is superseded. Pass 1 accepted that kill without the
  spec. Its replacement `M7-loose-filter-as-zero` (`RUNS.json:816`) maps loose
  filters to 0 and is killed at the test's own reconstruction (`image.rs:2885`
  in the composed tree). That is a real, non-equivalent mutant.

## Pass 1 nitpicks, checked

- **N1.** `docs/hld/08-rendering-spec.md:378` to 380 drops 16-bit from the
  raw path and states that the ordinary decoder refuses it. The fixture is
  renamed `invalid-depth-16`, with a comment (`image.rs:2785` onward).
- **N2.** HLD 08 (`:347` to 350) now separates an unused invalid source, whose `FontId` is
  unnamed, from a shadowed invalid duplicate, whose `FontId` is named and binds
  the valid last source. This is accurate against `writer.rs:507` to 520.
- **N3.** `engine.rs:24476` snapshots `warm.pages` before the changed-map
  layout and compares after it. It is no longer a tautology.
- **N4.** `image.rs:417` declines any chunk kind other than IHDR, IDAT or IEND
  before listing it. The final order and count check is unchanged, so the set
  of qualified PNGs is the same (every fixture result is unchanged in the
  logs). The scratch list now holds only accepted kinds. This is the only
  product change in the commit and it changes no output.
- **N5.** `engine.rs:28462` adds the `result_font_ids` leg to the capacity
  roster.

## Evidence applicability

- The E1 to E5 "pre" logs (`logs/mut-pre-E*`) ran on a pre-commit
  `document.rs` (sha c6c98f44) that rustfmt later changed. The same five
  mutants were rerun on f58b5f6b (`logs/mut-comp-E*`) and fail at the same
  assertions. I confirmed that the full fx306 test region of `document.rs`
  (from `fx306_history_document` to the module end) is identical in cfcdd9eb
  and f58b5f6b. So are `writer.rs`'s `fx306_count_real_completed_work` and
  `try_pdf_png_stream`. The composed kills therefore apply to this commit's
  text.
- `logs/109` hash harness 49 entries match before the merge. The only product
  delta since pass 1's 49 of 49 is the N4 decline, which changes no output.
- The other pass 1 claims (M1 to M11 except the M7 record above, D1 to D6, L8,
  M12 defensive) are unchanged by this commit, and their composed reruns are
  RED as recorded.

## Not found

- **correctness**: no new logic error. N4 is the only product edit.
- **contract**: no new behaviour beyond the plan and r4. The legs added for
  S3 match the A306-2 row and section E.
- **panics**: no new indexing or arithmetic on untrusted input.
- **ooxml**: no change.
- **tests**: every pass 1 test gap is closed with a discriminating mutant.
- **structure**: no new type, trait, file or module. The tests use existing
  helpers and existing bundled fonts.
- **commit hygiene**: the message has the `Tests,` and `Harness,` trailers, no
  `Co-Authored-By`, no dash and no semicolon.
