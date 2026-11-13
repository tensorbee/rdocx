# F-X300, all aspects, pass 2

**Reviewed**: `git -C rdocx-s961-f-x300-claude diff 6a05cd80`, committed eabd8b67
plus the uncommitted tree. 8 files, +3930 -100. The worktree diff is byte
identical to the frozen `FINAL-full-vs-Base-6a05cd80.diff` (sha256 c2ceac2c)
and the uncommitted part to `FINAL-uncommitted-vs-eabd8b67.diff` (sha256
abc6f61f). Final blobs are font.rs 3cab217b, line.rs 8888fda6, engine.rs
9a12726a and document.rs 56be64c0. The change since pass 1 was read as the
difference from the pass 1 blobs (font.rs ede2c8fc, engine.rs ed560171),
which were rebuilt from `pass0-FINAL-full-vs-Base-6a05cd80.diff` in a scratch
directory that has since been removed.

**Contract read**: `.claude/plans/F-X300-design.md` at canonical d4192062
(sha256 69424a71), including INT amendment 2 sections 0 to 14 and the note on
unreachable LOCAL subcases. Also read: `F-X300-amendment-contract-pass-{1,2,3}.md`,
`SUPERSEDED-by-amendment-2.txt`, `amendment-2/`, RUNS 051 to 109 and the
progress file.

**Verdict**: 0 defects, 2 smells, 5 nitpicks

## Pass 1 findings

| ID | Disposition |
|---|---|
| D1 | Closed by amendment 2 and its implementation, see the conformance and check sections |
| D2 | Closed. `engine.rs:3862` destructures `CT_TblGrid` field by field. `grid_change_xml` and `extra_xml` refuse, and `columns` is the only admitted field. RED 051 failed at refused case 7, the grid change |
| D3 | Closed. `layout` and `layout_with_provenance` bind their complete result and clear only the rows on Err, through `clear_restart_owner_rows_on_error` (`engine.rs:4648`). Its generic parameter has two instantiations today. RED 051 failed at `!rows_after_early_layout && !rows_after_early_provenance` |
| D4 | Closed. The comparator in `binary_search_by` and the seal pass are counted. M4, a linear `position` mutant, was killed in run 059 with 1334 matcher comparisons. N4 records one residual gap |
| D5 | Closed. L8 adds raw, drawing-holder and failure-atomicity cases. L6 adds content-control, revision, table-control and malformed raw refusals, with characterization legs for the two subcases the amendment records as unreachable. L7 adds a row transfer and a check that no row names the dead backing |
| S1 | Closed. `cache_tier_bytes` is the single six-tier sum used by both admissions |
| S2 | Closed. Progress lines 24 to 34 now cite the correct logs. Each cited run was checked against its log |
| Nits | The constant copy counter is removed. HLD 15 is reflowed. Plan citation drift is recorded in the progress file. The HLD 12 wording is rewritten, but S1 below shows the new sentence is still not true of every leg |

## Amendment conformance

- **Fields.** `ShapingMemo::scan_visits_since_drop` sits at `font.rs:594` and
  is initialised at 608. `Engine::paragraph_scan_visits_since_drop` sits at
  `engine.rs:3086` and is initialised at 4461. The only zero assignments are
  in the two discard bodies (`font.rs:631`, `engine.rs:7260`). The only other
  writes are the saturating adds after the scan routes (`font.rs:3308`,
  `engine.rs:6967`).
- **Gate.** It sits only at the two lookup callers (`font.rs:3226` to 3230,
  `engine.rs:6918` to 6924). The length test comes first, so
  `index_build_budget` never sees `rows == 0`.
- **`prepare_*`.** `prepare_lookup_index` is byte identical to pass 1.
  `prepare_paragraph_lookup_index` gains only the `cfg(test)` reserve error
  counter that section 8 names.
- **Probe and window.**
  - Shaping probes `min(24, n)` newest entries. `last` is bounded by
    `(fingerprint, n - probe)`, which equals `n.saturating_sub(24)`.
  - Paragraph probes `take(26)`. `first` is bounded by `(fingerprint, 26)`.
  - The probe adds nothing to the budget, and both compile-time `const _`
    checks sit beside their caps.
- **Comment text.**
  - The engine field comment reads "None is not built in this phase".
  - The lookup comment at `engine.rs:6925` to 6928 matches section 3.4 word
    for word.
  - `font.rs:591` is unchanged.
- **Exactness.** The probe visits the old route's first `min(L, n)` entries
  with the old predicate. The window excludes exactly those ordinals, so the
  bucket runs no Eq twice and selection is unchanged.

## Discriminating check

One check ran on the final sources in `/private/tmp/s961-f300-mic2-src`, with
its own target `/private/tmp/s961-f300-mic2-target`. It used toolchain 1.97.1
and `--locked --offline --jobs 2`. Both directories and the scratch
reconstruction were removed with `rm -r` afterwards. The scratch test is kept
as `reviews/mic2-shaping-check.diff` (sha256 e355d41c). It shapes each
whitespace word through the production `shape_text` with tracing on. It
counts trace visits, build rows, sort and search comparisons, and computes
the old newest-first visits independently.

```text
HLD 08 words:       lookups=32588 trace=39973180 rows=0 sort=0 search=0 new=39973180 old=39973180
CLAUDE.md x1:       lookups=1240 trace=406575 rows=0 sort=0 search=0 new=406575 old=406575
CLAUDE.md x20:      lookups=24800 trace=1032424 rows=731 sort=7333 search=506484 new=1546972 old=11090465
```

The pass 1 stream now does exactly the old work. A lookup-heavy stream builds
once and does 0.14 times the old work. The HLD 08 file has grown by 12 words
since pass 1. D1 is closed in production, not only in the amendment's model.

## Smells

### S1, the shaping legs do not assert semantic success before their work assertions
`crates/oxml-layout/src/font.rs:5254`

The paragraph legs all start with `fx300_layout_counted` (`engine.rs:19368`),
which asserts the hit and build deltas before any trace or counter. The
shaping legs have no such precondition.

- S1's first assertion is the 2,016 trace length (font.rs:5254). Its shape
  equality checks start only at step 3.
- S2 (`font.rs:5437`), S3 (`font.rs:5471`) and S4 (`font.rs:5492`) never
  assert a shaped output or a `shaping_memo_counts` hit or miss delta, even
  though section 8 states "64 misses", "Miss t100" and "Miss t24".
- RED 081 therefore failed S1 to S4 at pure work assertions (trace 2,016,
  count 4,199, count 744, trace 2,096,128) with no semantic success observed
  first.
- The existing L2 leg's RED fires at its prelude counter tuple (shim line
  4883) before any `fx300_assert_shape`.

Plan line 503 requires semantic success to precede intended RED and GREEN
work assertions. `docs/hld/12-testing-strategy.md:1890` now says every RED
leg does so. The shim leaves shaping output unchanged, so the RED is not
wrong. But for these five legs, a failure at a work assertion cannot be told
apart from a semantic failure. Asserting the miss or hit delta and the shaped
output at the head of each leg would close this.

### S2, the regression and hash evidence predates the final production sources
`.claude/scratch/F-X300-progress.md:104`

The progress file says the P1 evidence, including adjacent groups 076 and 077,
is unaffected by the amendment (progress:104 to 105). It lists final gates as
fmt, clippy, LOCAL12, no-default, prose and skills (progress:122 to 124).
That leaves these gaps.

- Groups 076 and 077 ran on font af9e8782 and engine 838fb871. The amendment
  then changed both production lookup routes.
- The hash harness last ran as 048, on the pass 1 sources.
- Since 048, P1 changed production code: the grid predicate and the wrapper
  error path. The amendment changed shaping and paragraph lookup.
- After 048, no default-feature `oxml-layout` suite, `rdocx-layout` lib suite
  or `rdocx` lib, integration or regression suite ran. Run 038, the default
  `oxml-layout` suite, is superseded for L2, and 109 is no-default only.

Section 5 argues output equality from source, and this review's check agrees
on the shaping stream. But the plan's test gate is "regression with the hash
harness unchanged", and the adjacent-group comparison was the evidence that
the shaping path left the pre-existing failures unchanged. Both need a run on
the final blobs. Whether `/verify --scoped` or the INT provides it is a
routing choice. The progress claim should not be carried forward as current.

## Nitpicks

- `docs/hld/03-architecture.md:296`, the added wrapper sentence leaves a 121-character line among 80-column neighbours.
- `crates/rdocx-layout/src/engine.rs:19562` and `:19611`, P-gate and P-err discard the counters from their cold layouts without asserting them. Section 8 says "every step is asserted, so no prelude goes unasserted". The values are provably zero, because a fresh engine's first layout has reads off. P-miss and P-reduce likewise discard cold traces unasserted.
- `crates/oxml-layout/src/font.rs:5388`, step 9 sums only trace and search into `new`. Rows and sort deltas, which section 4.1 counts as work, are never asserted to be zero over those 100 lookups. A rebuild-every-lookup mutant is still killed at step 10 by the decline count. The S1 tail at font.rs:5420 and the S2 tail also leave their last lookups' counters unasserted before the recorder zeroes them.
- `crates/rdocx-layout/src/engine.rs:25510`, the matcher comparison check is only an upper bound. A lower bound such as `comparisons >= searches` would also catch a lookup whose counter line was removed.
- `.claude/scratch/F-X300-progress.md:64`, "Deviations and limits" still says rows clear only at the tail, that the grid is admitted and that rebuild cost is a risk. "Last green check" at progress:79 still names runs 032 to 041. Both are superseded by later sections of the same file.

## Leg structure and the recorder

- **Leg isolation.** Each leg builds its own `FontManager` or `Engine`, so no
  production state crosses legs.
- **What the recorders reset.** `fx300_leg` (`font.rs:5166`) and
  `fx300_paragraph_leg` (`engine.rs:19302`) reset only thread-local
  observers: trace, build, sort, search and reserve-error counters, and the
  fail and trace flags. They restore the fail flag after a caught panic.
  Nothing else runs between legs.
- **Masking.** The recorders cannot hide a leak from one leg into the next.
  They can drop a leg's own unasserted tail, which is the third nitpick.
- **Failure reporting.** `catch_unwind` reports every failed leg, and the
  test fails if any leg did.

Paragraph preconditions precede their work assertions in every leg. P-err
asserts `Err` and the (74, 0) delta before its trace, rows and search
assertions. The shaping legs are S1 above.

## Mutants

Mutants M-B-1, M-gt, M-probe+1, M-probe-1, M-no-probe, M-no-window,
M-no-insert-reset, M-no-stage-reset and M-no-tail-reset (runs 087 to 095)
all compiled. Each failed at a trace, count or work assertion of the legs
`mutant-results.json` claims.

- M-B-1 failed S1 at its step 4 trace (24 against 64) and P-chain doc A at
  (3015, 2904).
- M-gt failed S3 and P-gate at their build tuples.
- M-no-window failed S1, where ordinal 50 was visited twice, and P-chain at
  trace 3071.
- M-no-insert-reset failed the existing leg on count 142,947 against 1.
- M-no-tail-reset failed only P-err, as section 14 predicts.

Every two-file mutant fails at least one leg on each side. The mutants were
applied to `font.rs.green` (a7551b89), not the final 3cab217b. The difference
is test-only: a closure versus a function path in one leg call, and the S4
loop counter. Final LOCAL12 runs 106 to 108 pass on the final blobs.
Clippy 105 used `-D warnings` with all features.

## Pre-existing failure groups

The amendment changes the shaping lookup route on every layout and the
paragraph route on warm relayouts. Two sets of groups could be affected.

- **Adjacent groups:** f266a mixed script, `word_line_height_regressions`,
  `dense_form_matches_reviewed_one_page_geometry` and `floating_table_placement`.
- **Layout-consuming:** `watermark_renders_behind_body_text_on_every_page`
  and `issue424_columns_vertical_alignment_and_line_numbers_use_effective_band`.

Run 077's byte-identical result covers the pre-amendment engine only (S2).
The comparison and comment groups do not pass through either lookup.

## Not found

- **`correctness`:** gate arithmetic and short-circuit, probe and window
  bounds, exact candidate order, the reset-only-in-discard invariant across
  every queue mutation site, wrapper error clearing, the grid predicate and
  restart comparator counting. None produced a finding.
- **`panics`:** `ilog2` is reached only with `rows > 24`. `rows - probe`
  cannot underflow. Index slicing keeps `first <= last`.
- **`ooxml`:** no reader, writer or schema change.
- **`structure`:** no new trait, module, file, feature or binary.
  - `clear_restart_owner_rows_on_error<T>` has two instantiations today.
  - `index_build_budget` has one copy per file, as section 3.1 specifies.
  - The immediately invoked closure in `layout_with_provenance` only binds
    the old body's result.
- **Exclusions:** F, T, SA and R production outside the pass 1 delta and the
  amendment was not re-reviewed beyond its pass 1 scope. No final hash,
  pixel, native, Python, WASM or timing rider was evaluated.
