# F-X300, all aspects, pass 1

**Reviewed**: `git -C rdocx-s961-f-x300-claude diff 6a05cd80`, committed eabd8b67
plus the uncommitted tree. 8 files, +2783 -79: `crates/oxml-layout/src/font.rs`,
`crates/oxml-layout/src/line.rs`, `crates/rdocx-layout/src/engine.rs`,
`crates/rdocx/src/document.rs`, HLD 03, 08, 12 and 15. The worktree diff is
byte identical to the frozen `FINAL-full-vs-Base-6a05cd80.diff` (sha256
54bfb6c7) and the uncommitted part to `FINAL-uncommitted-vs-eabd8b67.diff`
(sha256 8380f052). The committed font.rs and line.rs blobs are ecd81ebd and
6f8adf4b, the held port. The only uncommitted font.rs change is the test-only
`irrefutable_let_patterns` allow.

**Contract read**: `.claude/plans/F-X300-design.md` with every amendment, the
whole-contract REPORT (abc7bc80), the storage closure-2 and C-Weak projection
REPORTs it adopts, the claim transfer in `docs/sprints/CURRENT_SPRINT.md` and
HLD 03, 08, 12 and 15.

**Verdict**: 5 defects, 2 smells, 4 nitpicks

All line numbers below refer to the reviewed worktree unless a plan or report
path is named.

## Defects

### D1, every index mutation forces a full rebuild, so the miss path does more work than the old scan
`crates/oxml-layout/src/font.rs:692`, `crates/oxml-layout/src/font.rs:3208`,
`crates/rdocx-layout/src/engine.rs:7344`, `crates/rdocx-layout/src/engine.rs:6872`

Shaping inserts on every miss (font.rs:3283), and `insert` drops the index
first (font.rs:692). The next lookup calls `prepare_lookup_index`
(font.rs:3208), which pushes all n rows and sorts them. Paragraph staging drops
the paragraph index (engine.rs:7344) and the next lookup rebuilds it
(engine.rs:6872). The old route was one newest-first or oldest-first u64
fingerprint scan with no allocation. The new miss route is n pushes, about
n log n tuple comparisons and one fresh allocation of up to 32 KiB.

One discriminating check measured this on the reviewed source. It used an
isolated copy at `/private/tmp/s961-f300-mic1-src` (font.rs ede2c8fc, line.rs
8888fda6) with its own target `/private/tmp/s961-f300-mic1-target`. It added one
scratch test, retained as `reviews/mic1-shaping-check.diff` (sha256
1d2ec974). The test shapes each whitespace word of `docs/hld/08-rendering-spec.md`
in order with Carlito 11pt through the production `shape_text`, and it counts
the old newest-first scan visits beside the production index counters. The
argv was `cargo test --locked --offline --jobs 2 -p oxml-layout --lib --
--exact font::mic1_check::mic1_shaping_miss_rebuild_work --nocapture` with
toolchain 1.97.1. The test exited 0 with this output.

```text
MIC1 lookups=32576 hits=21706 misses=10870 entries=2048 lookups_that_rebuilt=10869 build_rows=20163584 sort_comparisons=227072539 search_comparisons=775290 old_scan_fingerprint_visits=39950798
```

So 10,869 of 32,576 lookups rebuilt the whole index. New structural work is
about 248 million row visits and comparisons against 40 million old
fingerprint visits, roughly six times more, plus 10,869 allocations. The
CLAUDE.md word stream gives 2.7 million against 0.41 million. This is a
synthetic one-shape-per-word stream, not the real layout call pattern, and no
timing is claimed. The cost relation itself is source-determined. It holds for
any miss-heavy workload, which includes every cold render.

The plan requires real visit reduction (plan:105). The adopted REPORT requires
that "an implementation must count work introduced by its own
guard/predicate/index builds, not only avoided calls" (whole REPORT:137). No
LOCAL control does that for the miss path. L2 zeroes the build counters at
font.rs:4860, after a 64-call miss and insert prelude whose rebuilds were
never asserted. L5 asserts the doubled build rows as the expected value at
engine.rs:18982. The implementation follows plan:386, which requires the index
to be dropped before every queue or pending headroom mutation. So this is also
a design closure gap. Remediation needs a Root plan amendment, for example
incremental maintenance, a FIFO-stable ordinal, a headroom recheck instead of
a drop on pending stage, or a lazy build threshold. The amendment then needs
a control that compares miss-path build, sort and search work with the old
scan visits.

### D2, the plain owner domain admits the whole table grid, including its revision and raw children
`crates/rdocx-layout/src/engine.rs:3860`

`restart_owner_is_plain` destructures `CT_Tbl` with `grid: _`. `CT_TblGrid`
(`crates/rdocx-oxml/src/table.rs:1401`) holds `grid_change_xml`, which is the
preserved `w:tblGridChange` revision subtree, and `extra_xml`, which holds
unmodelled raw children. Both are admitted. Any future `CT_TblGrid` field is
admitted too. The plan says tables, rows and cells have no
properties/control/raw data, and that the predicate must not use `..` to
auto-admit future fields (plan:279-285). The REPORT says to exclude raw/opaque
XML and revisions (whole REPORT:80). A table with a `w:tblGridChange` or a raw
grid child therefore gets an owner row that the selected domain forbids.
Output is not shown to change, because a live same-allocation Weak implies
identical writer bytes. But the eligibility domain is wider than the approved
one, and the refusal list at engine.rs:25178 has no grid revision or grid raw
case. The writer disclosed this as a limit. No amendment approves it.

### D3, early public-wrapper errors do not clear the owner rows
`crates/rdocx-layout/src/engine.rs:5030`

Rows clear only at the tail of `layout_inner`, when its bound result is Err.
Errors that return earlier leave the rows in place. These are
`prepared_semantic_layout_input(input)?` in `layout` (engine.rs:4603),
`prepared_semantic_layout_input` and `SourceRegistry::for_input` in
`layout_with_provenance` (engine.rs:4684-4686), and the early `?` returns
inside `layout_inner` for the generated source registry, `sequence_snapshot`
and `load_embedded_fonts`. The adopted storage closure-2 REPORT:84 and :93
selects a specific mechanism. Each public wrapper binds its complete result,
clears only the optional keys on Err and returns the same result, "to cover
every early question-mark return". The whole REPORT:106 repeats it, and
plan:457 lists errors in the complete lifecycle worklist. The retained rows
stay consistent with the unchanged restart record, so no wrong output
follows. The approved clause is still unmet, and HLD 03 now says the rows are
cleared "on a refused layout" (`docs/hld/03-architecture.md:289`), which is
true only for late errors. L7 exercises only a late error, a non-stable
frame state.

### D4, the restart row lookup work counter is an entry marker, not traced through the search
`crates/rdocx-layout/src/engine.rs:3885`

`FX300_RESTART_ROW_SEARCHES` increments once at function entry. The
`binary_search_by_key` at engine.rs:3886 and the sealing pass at
engine.rs:3961 are not counted. L6 asserts only call and hit counts
(engine.rs:25047). If the binary search were replaced by a linear
`iter().position`, every L6 assertion would still pass. The plan requires the
work controls to count "the producer remap, sort and seal as well as matcher
comparisons" (plan:222-223). The storage REPORT requires that "a deliberately
restored full-scan lookup must be visible to this work discriminator, not
merely a synthetic entry marker". `/verify` says to trace work counters through
the actual loops they claim to bound. Remap and sort comparisons are traced
correctly. Matcher comparisons and the seal pass are not.

### D5, approved LOCAL subcase predicates are not executed
`crates/rdocx/src/document.rs:83683`, `crates/rdocx-layout/src/engine.rs:24920`,
`crates/rdocx-layout/src/engine.rs:25207`

Plan:461 adopts every subcase predicate of the whole REPORT for the twelve
names, and plan:484 requires every subcase outcome. These are absent.

- L8 has no raw path, no drawing path and no failure-atomicity case. Its
  fixtures cover a plain paragraph and table, a pPr paragraph, a fldSimple,
  an sdt, a tracked insertion and an even-header section, and nothing else.
- L6 has no content-control or revision refusal for the plain domain, and
  no invalid-XML input. It has no real writer failure. The only failure is a
  synthetic `Unserializable` slot written directly at engine.rs:25067, while
  the subcase reads "Real writer failure stays failure". There is no
  note-after-writer failure showing that no key is created.
- L7 never carries rows through a compatible `take_if_compatible` transfer.
  It never observes the final backing release, and it asserts only that the
  rows become None at engine.rs:25399. The no-slack branch at the
  restart replacement site is not reached. The writer disclosed that last
  item, and the six seams do cover the shared enforcement function.

Several of these are evident from source, such as the literal
`BodyContent::ContentControl(_) => false` arm. The roster still requires
executed outcomes, and a source reading is not an observed result
(plan:507).

## Smells

### S1, the aggregate byte policy is now summed in two places
`crates/rdocx-layout/src/engine.rs:7212`

`cache_aggregate_bytes` repeats the six-tier payload sum that
`restart_candidate_fits_aggregate` (engine.rs:7305) already computes, and it
adds the restart record. The paragraph index admission uses the first sum.
Payload and row admission use the second. A future cache tier added to one
and not the other would let the optional index exceed the shared 64 MiB
envelope without any test failing.

### S2, progress run citations do not match the retained logs
`.claude/scratch/F-X300-progress.md:26`

The progress file cites R1 GREEN as 018 and swap RED as 019. In the logs,
018 is `R1-green-3`, a compile error (E0308), 019 is the passing GREEN and 020
is the swap RED. The R2 citations "RED 024, GREEN 026 and 027, M2 028"
(progress:30) point at a GREEN, the M2 mutant and the R3 RED. The real runs
are 022, 024, 025 and 026. The R3 citations "RED 029, GREEN 030" (progress:34)
point at the M3 mutant and the fmt gate. The real runs are 027 and 028. The
E and LOCAL12 citations are correct. An integrator who copies these IDs would
cite a compile failure as GREEN.

## Nitpicks

- `crates/oxml-layout/src/font.rs:4541`, `FX300_BUNDLED_COPY_BYTES` is never incremented, so `copies == 0` at font.rs:4811 is constant. Source `Arc::ptr_eq` and `registrations == 32` carry the real proof, so this term must not be cited as copy evidence.
- `docs/hld/12-testing-strategy.md:1890`, the sentence that semantic assertions come first and work assertions last is not true of L5. Its work assertions at engine.rs:18976-18982 precede the semantics of subcases 3 to 7.
- `docs/hld/15-build-and-toolchain.md:49`, the reflowed paragraph leaves one line far longer than its neighbours.
- `.claude/plans/F-X300-design.md:14`, the plan's source line pins (font.rs4237, line.rs1650, engine6518) predate F-X298 and no longer match. The worker found the right seams, so this is citation drift only.

## Writer-flagged limits, judged against the plan

- Line pins shifted after F-X298. Nitpick only, recorded above.
- Positive retry activation unproved. Acceptable. Whole REPORT:129 allows a
  negative eligibility control and says an unreached positive stays
  unproved. Both fixtures disable restart reuse under the old rules, and HLD
  12 discloses it.
- Errors clear rows only at the layout_inner tail. Unmet contract, D3.
- No-slack restart admission branch unreached. A tolerable part of D5,
  because the same enforcement function is covered at all six seams.
- Charge overflow and the non aarch64-macOS None branch are source-only.
  Acceptable. Overflow needs a capacity near `usize::MAX / 32`, the checked
  chain returns None and drops only rows, and plan:444-446 makes other
  targets return None by design.
- Table grid allowed in the plain domain. Unmet contract, D2.
- Rows dropped when a suffix source ordinal falls in the prefix. Correct, not
  a limit. The body producer takes those positions from the old prefix
  (engine.rs:6601), so the prefix row is the true association, which is the
  plan's prefix priority.
- Rebuild cost on every insert or stage. Defect D1.

## R3 judgment

R3 is accepted without new production source. Integrated F-X298 already
gates every reached projection `make_mut` behind `layout_projection_may_touch`.
That covers Engine prepare at engine.rs:14750 (predicate at engine.rs:14686), Native semantic projection and
Native physical binding (predicate at `crates/rdocx/src/document.rs:20414`). The F-X298
predicate is broader than the F-X300 plain domain, and it is F-X298's
approved contract. L8 shows only the projected revision slot detaching
through Native `build_layout_input`. L6 warm writes of 1 show plain owners
surviving Engine preparation, because each row binds the postprojection owner
and would die if that owner were detached. M3 (`R3-mutant-M3-no-inspect.diff`)
fails L8 at its detach assertion. The missing L8 subcases are D5.

## Slice evidence challenge

- E (L5): RED 006 failed at `fingerprint-miss visits 88` under the
  same-source sensitivity overlay `E-RED-overlay.diff`. That overlay restores
  the old oldest-first scan with the same trace closure, after the subcase 1
  and 2 semantics. This is genuine. Subcases 3 to 7 use new index functions
  and are GREEN only, backed by mutant M1 (011). Trace, build, sort and search
  counters sit in the real loops and closures.
- R1 (L6): RED 014 and swap 020 fail on writer counts after the semantic
  assertions. The counts come from the real memo `compute`. The search
  counter is D4.
- R2 (L7): the first RED attempt 021 failed on a Weak count, which is a
  semantic assertion. It is superseded by 022, which fails only at
  `!rows_after_failure`. M2 (026) proves that the backing term decides the
  six seam outcomes.
- R3 (L8): 027 fails only at the final Weak count tuple with the Base engine
  swapped in.
- LOCAL12: runs 033 to 035 hold exactly the twelve names, built from final
  sources (font ede2c8fc, line 8888fda6, engine ed560171, document 645d268c).
  Clippy 037 used `-D warnings` with all features. Fmt 032 and prose 040
  pass.

## Pre-existing failures

The 16 integration and regression panic sites are identical at Base and at the
final tree. The two rdocx lib and one rdocx-layout failures move by exactly
the inserted test lines and hit the same assertion. Four groups exercise paths
F-X300 changes: `f266a_mixed_script_typography`, `word_line_height_regressions`,
`dense_form_matches_reviewed_one_page_geometry` and the
`floating_table_placement` group. Those paths are the SA prefilter, the
scalar offsets, shaping memo lookup and bundled font selection. While these
tests fail at Base, they cannot show that F-X300 preserves those geometries.
The INT repair should rerun them on F-X300.

## Not found

- `correctness`: candidate order (newest shaping, oldest paragraph),
  same-fingerprint Eq before context, index ordinal validity across all
  paragraph_cache and shaping memo mutation sites, the Weak and `make_mut`
  owner proof, the prefix and suffix row remap and sealing, the incomplete-body
  refusal, the backing Layout relation and the scalar cursor fallback. None
  produced a finding beyond D1 to D4.
- `panics`: all new indexing is guarded by invariant or `checked_sub`. Test
  counters only unwrap in `cfg(test)`. No new arithmetic on untrusted input
  can overflow beyond the old casts.
- `ooxml`: no reader, writer, child order or namespace change.
- `structure`: no new trait, generic, `Box<dyn>`, module, file, feature or
  test binary. `dyn AsRef` is fontdb's required Source API, as the plan
  records. S1 is the only duplicated policy.
- Exclusions: the F, I-shaping, T and SA production bodies were checked for
  port fidelity and the D1 cost path. Their prior independent preflights were
  not re-run. No final hash, pixel, native, Python, WASM or timing rider was
  evaluated.
