# F-X300, INT amendment 2 version 2 (budgeted build with old-order probe), design contract pass 2

**Reviewed**: `~/rdocx-temp-custody-20261112/s961-f300-amendment-2/AMENDMENT.v2.md`, sha256 7e7eefd92652678b9c95e15243cba82ab8d616632b2297c0e484cb968b9af0ca, 310 lines. `prose_check` on it reports 0 violations.

**Contract read**: `.claude/plans/F-X300-design.md` (sha256 57d59a26, matching the draft's pin), the adopted whole REPORT (abc7bc80), `.claude/WORKFLOW.md:92` to 96, `.claude/commands/design.md:158` to 162, pass 1 (`F-X300-amendment-contract-pass-1.md`, sha256 cf0f4960) and microscope pass 1 (9319986b).

**Source read**: the reviewed blobs only. `crates/oxml-layout/src/font.rs` ede2c8fc and `crates/rdocx-layout/src/engine.rs` ed560171, HLD 03 31770ef2, 08 afd5fbef and 12 18826797. The drafter's reconstructions under `/private/tmp/s961-f300-amd2-src/rev` match those digests. Every `font.rs` and `engine.rs` line below is a line of those blobs. The live worker files are now `font.rs` af9e8782 and `engine.rs` 838fb871 and were not used for citations.

**Std sources**: the seven files in `amd2-check/std-1.97.1-sort/` match the digests in section 0 of the draft. As an independent provenance check I compared them with the local `rust-src` of toolchain 1.99.0. `unstable/quicksort.rs`, `unstable/heapsort.rs`, `unstable/mod.rs` and `shared/pivot.rs` are byte identical. `shared/mod.rs` and `shared/smallsort.rs` differ only in two specialization attribute lines (`rustc_unsafe_specialization_marker` against `rustc_allow_lifetime_dependent_specialization`). No comparison count depends on those lines.

**Reproduction**: I rebuilt the custody `amd2-check/check.rs` (86c3993e) with toolchain 1.97.1 `rustc -O --edition 2024` in `/private/tmp/s961-f300-amd2-rev1` and ran it on `git show 6a05cd80:docs/hld/08-rendering-spec.md` (1e6daae1), the reviewed HLD 08 and `CLAUDE.md` (c2d984ba). Both outputs equal the custody outputs `out-1.97.1-base08.txt` and `out-1.97.1-rev08.txt` except for the input path echoed on line 24. No repo build or test ran.

**Verdict**: 1 defect, 2 smells, 4 nitpicks

The selected design is sound. Lemmas 1 to 3 and the theorem hold against the pinned sources. Selection and Eq order are exact on both routes. Every pass 1 finding is closed except as noted below. The one defect is in the mutant matrix, not in the rule.

## Defects

### D1, the "missing tail reset" kills are model artifacts, because the model omits the restart-replacement drop that always precedes the tail on success
`AMENDMENT.v2.md:252`, `AMENDMENT.v2.md:259`, `AMENDMENT.v2.md:293`, `crates/rdocx-layout/src/engine.rs:6578`, `crates/rdocx-layout/src/engine.rs:4942`, `amd2-check/check.rs:1281`, `amd2-check/check.rs:1307` to 1328

The check's paragraph engine model ends every layout with `tail()`, which applies the Tail reset and then publishes (check.rs:1281 to 1287), and `warm` performs only the Start, Stage and Tail resets (check.rs:1307 to 1328). Production also runs `self.discard_paragraph_lookup_index()` at engine.rs:6578 ("Restart replacement changes aggregate headroom in every branch"). That line sits in `layout_transaction` after every paragraph lookup and after the last `?` that can be reached on success (engine.rs:6554). `layout_transaction` has no early `return Ok` (the returns between 5036 and 6578 are the `Err` returns at 5681, 5840 and 5978 and the `?` sites). So on every successful layout the count is already 0 when 4942 runs, and no lookup runs between them. The draft states this fact itself to classify 6578 as equivalent (AMENDMENT.v2.md:259: "No paragraph lookup runs between 6578 and 4868 or 4942"). The same fact makes deleting the 4942 discard call unobservable on success.

The kill matrix nevertheless marks NoResetTail killed in P12, Pchain, Pdecl, Pstart, Pgate and Pred, all through "V after layout" or "count 0 after the layout". In production every one of those observations holds under the mutant, so NoResetTail survives every listed leg. Section 8's P-chain kill list ("missing tail reset", AMENDMENT.v2.md:252) and the D3 closure ("every mutant listed in section 8 is killed", AMENDMENT.v2.md:293) are therefore unsatisfiable as written. A writer who runs the mutant will get GREEN where the contract promises RED.

Separately, 4942 and 6578 cover each other on success. The 4942 discard is distinguishable only on a layout that errors after paragraph lookups and before 6578 (for example the `Err` returns at engine.rs:5681, 5840 and 5978, or the `?` at 6554). On that path 6578 is skipped and 4942 is the only reset. The repair is one of:

- Add a white-box leg that observes the count after such an erroring layout.
- Declare 4942 equivalent on success beside 4868, 4906 and 6578, and remove NoResetTail from the kill claims.

Either way, the model should gain the 6578 reset so that its matrix describes production. No other leg value changes, because 6578 runs after the last lookup of each pass. I checked the other model sites against production. Start (4807), Stage (7344), Publish (7285) and the shaping Insert (692) are real drop sites at the points the model places them. There is no other paragraph discard inside `layout_transaction` (the production discard calls are 4517, 4807, 4868, 4906, 4942, 6578 and the six seams at 7285 to 7479). NoResetStart (P-start), NoResetStage (P-miss), NoResetInsert, NoResetBody, DeclineRetry and the threshold, gate, probe, window and bucket mutants are killed in production as claimed.

## Smells

### S1, the invalidated-run list misses three L5 GREEN runs and lists three runs that never ran L2 or L5
`AMENDMENT.v2.md:195`, `AMENDMENT.v2.md:197`, `s961-f300-claude-impl-1/RUNS.json`

The draft invalidates "runs 000, 033 to 035, 065 to 067, 074 and 075, for those two names only". From the `--exact` argv in RUNS.json:

- Runs 024 (R2-green-2), 052 (P1-D2D3-green) and 058 (P1-D4D5-green-5) exited 0 and include `engine::tests::fx300_paragraph_index_preserves_eq_order_and_lifecycle`. They are absent from the list.
- Runs 035, 067 and 075 are the `rdocx` (Native) LOCAL12 runs and do not include either changed name.

The draft also says the P1 runs 051 to 077 "remain applicable", which is true for the other names only. Correct the list to 000, 008, 010, 011 (mutant), 024, 033, 034, 052, 058, 065, 066 and 074, each for L2 or L5 only.

### S2, the proved bound is scoped to one std sort, but the plan text does not say so
`AMENDMENT.v2.md:100` to 109, `AMENDMENT.v2.md:143`, `AMENDMENT.v2.md:265`, `AMENDMENT.v2.md:309`

Lemma 1 is a hand proof over the 1.97.1 sort sources, and I confirmed it against them, as described under "Questions answered" below. The crates publish with MSRV 1.93 (`CLAUDE.md`), and a downstream build may use any later toolchain. For 1.93.0 the draft has only equal counts on its tested inputs, not a source proof. The replacement for plan line 105 (AMENDMENT.v2.md:143) and the HLD 03 sentence (AMENDMENT.v2.md:265) state the factor 2 without that qualifier. Output and selection never depend on it. Only the work ceiling does. The plan row and HLD 03 should say "for the pinned toolchain's sort". The plan should name a requalification of Lemma 1 when `rust-toolchain.toml` changes. The legs' `n - 1 <= sort <= W(n) - n` interval is a useful tripwire at the leg sizes, but it is not a requalification.

## Nitpicks

- `AMENDMENT.v2.md:53` cites permission at `font.rs:1512` and source rebuild at `font.rs:1753`. Those are the `clear_poison` lines. The `clear()` calls that reach the discard body are `font.rs:1516` and `font.rs:1758`.
- `AMENDMENT.v2.md:71` says the comments at `font.rs:591` and `engine.rs:6874` to 6875 call None "unprepared". Only `engine.rs:3083` does. `font.rs:591` says "an empty declined index". `engine.rs:6874` to 6875 does need rewording, because "Its forward ordinals keep the oldest-first candidate order" no longer describes the probe followed by the windowed bucket.
- `AMENDMENT.v2.md:66` to 69 define the probe as "the first `L` entries" and rely on "in production that implies `n > L`". L2 and L5 build indexes directly through `prepare_*` at small n (`font.rs:5037` at n = 1, `engine.rs:19011` and `engine.rs:19073` at n = 13). None of them then looks up through that index, but the route should be total. Say the probe visits `min(L, n)` entries, as the model does (check.rs:379, check.rs:1001), or that the lookup asserts `n > L` in the indexed branch. The shaping bound already uses `saturating_sub`.
- `AMENDMENT.v2.md:45` defines a phase as the interval between two discard calls, and Lemma 3 relies on "both routes see identical queues". The paragraph queue is also mutated at `engine.rs:4955`, 4958 and 4996 with no discard of their own, after the 4942 discard and the publish discards. That is harmless, because no lookup runs between those mutations and the next layout's 4807 discard. The proof should state the invariant it uses: no lookup runs between a queue mutation and the preceding discard.

## Questions answered

### 1. Pass 1 findings, checked against source and the check

| Pass 1 | Status in v2 | Evidence |
|---|---|---|
| D1 bound | Closed | Lemma 1 checked below. The reproduced output gives v2/old 1.0000 on the HLD 08 stream (no build), the CLAUDE.md stream and the D1 cycles, and a worst phase of 1.9135 on the depth-25 hammer, under the limit 49/25 |
| D2 search | Closed | `slice-mod.rs:2971` to 3016 and 4855 to 4859. The loop runs `ceil_log2(n)` times and then makes one final call, independent of the data. The reproduced part B holds for every n from 1 to 4,096 |
| D3 threshold and resets | Closed except D1 above | The exact build points exist at n = 64 and 65 (S1), 100 and 101 (S2), 71 (P-chain), and the gate boundaries 24 and 25 and 26 and 27. The values reproduce. All other kill cells hold in production |
| D4 invalidated evidence | Closed except S1 above | The section 7 rows match `font.rs:4860` to 5115 and `engine.rs:18895` to 18982 under the rule. The trace values 78 and 106, the 88 stage-0 visits and the build count 0 reproduce. The replacement E discriminator (P-chain doc B, segment 34 against 70 entries and 71 rows against 0) is genuine |
| D5 supersession | Closed | Section 6 covers 61, 105, 379, 384 to 388, 389 to 390, REPORT:42, 44 and 52 via 461, 493 to 494 and 508. Line 104 is correctly left unchanged |
| D6 work formula | Closed | There is no free constant. `old` is an exact per-lookup reference scan for shaping and a closed form for paragraphs, and sort is bounded by the Lemma 1 interval |
| D7 HLD | Closed | Section 9 edits HLD 03 at 277 to 282, HLD 08 at 1684 to 1688 and HLD 12 at 1890 to 1894, all within the plan's existing list |
| S1 paragraph leg | Closed | P-miss uses a warm layout over a retained 128, with stage drops and n the retained length (`engine.rs:7251`) |
| S2 declined state | Closed | Section 3.5 matches `font.rs:631` to 634 and `engine.rs:7247` to 7250 (the `is_some` early return, no second reserve) |
| S3 placement | Closed | The resets sit in `font.rs:625` and `engine.rs:7189`, and the gate at `font.rs:3208` and `engine.rs:6871` to 6873. Direct `prepare_*` setups keep building |
| S4 worker | Closed | Section 10 names the worker and the acknowledgment under `.claude/WORKFLOW.md:92` to 96 |
| N1, N2 | Closed | Blobs pinned with live offsets, and the fields renamed |

### 2. The bound

**Lemma 1 holds.** I checked each step against the pinned sources for `T = (u64, usize)` with distinct rows.

- `sort_unstable_by` maps one closure call to each `is_less` (`slice-mod.rs:3189` to 3193).
- For lengths above 20, `ipnsort` runs (`unstable-mod.rs:49` to 55). `find_existing_run` makes at most `n - 1` calls (`shared-mod.rs:33` to 44). The limit is `2 * (len | 1).ilog2()`, which is `2f` for every n of at least 2 (`unstable-mod.rs:136`).
- Each partition node calls `choose_pivot` (`shared-pivot.rs:7` to 62, which costs 3, 12, 39 or 120 calls for lengths below 64, 64 to 511, 512 to 4,095 and 4,096 to 32,767, by the `n * 8 >= 64` recursion). It then makes one ancestor test (`unstable-quicksort.rs:50` to 51) and the Lomuto cyclic partition (`unstable-quicksort.rs:139` to 155 and 249 to 337).
- The partition makes exactly one `is_less` per element of `v_without_pivot`. That is `len - 1` calls through the unrolled loop and then once for the gap value.
- With distinct rows the equal-partition branch (`unstable-quicksort.rs:51` to 58) is never taken. Every element of a right subslice exceeds its ancestor pivot, and the left recursion inherits an ancestor that is smaller than all of its elements.
- So a node costs at most `m + p(m) <= (19/16) m`, and the maximum ratio is at m = 64. Nodes at one limit value are disjoint, and there are at most `2f` such values (`unstable-quicksort.rs:37` to 42).
- Leaves of length up to 32 use `small_sort_general`, because `size_of::<T>() = 16` fails `has_efficient_in_place_swap` (`shared-smallsort.rs:858` to 861) and `16 * 48 <= 4096` (`shared-smallsort.rs:142` to 170).
- A small leaf costs two `sort8_stable` of 18 calls each when m is at least 16, `insert_tail` of at most i calls, and a bidirectional merge of at most m calls (`shared-smallsort.rs:241` to 290, 536 to 560, 606 to 675 and 754 to 830). Its maximum per element is 7.875, at m = 32. I recomputed this independently for every m from 2 to 32.
- A heapsort leaf makes `m + m/2` sift-downs of at most 2 calls per level (`unstable-heapsort.rs:16` to 30 and 37 to 77).
- `W(n) = 2n - 1 + ceil(43 f n / 8)` therefore holds, and `W(n) <= B(n)` for every n from 16 to 4,999. I checked that numerically, and it follows algebraically for f of at least 4.

**Lemma 3 holds.** A probe success is exactly the old route's first `o` visits. Otherwise `o >= L + 1`, and the windowed bucket visits only same-fingerprint entries at old-order positions `L + 1` to `o`, so `b <= o - L`. With `P(n) <= L` for n up to each cap, which the compile-time assertion pins, the new work is `L + P + b <= o + L <= 2o - 1`.

**The theorem holds**, including across phases and declined builds. A declined build reads no rows, so new work equals old. A built phase pays `V + W(n) + 2 * (o_j + ...)` with `V >= B(n) >= W(n)`. The gate's `n > L >= 24` gives f of at least 4. The count is reset only in the discard bodies, and the only production assignments of either index field are the constructors, the discard bodies and `prepare_*` (`font.rs:605`, 627, 634 and 687, `engine.rs:4423`, 7190, 7250 and 7278). So a build is always funded by visits on the same queue in the same phase, subject to the invariant in nitpick 4.

### 3. Exactness

**Shaping.** The probe visits ordinals `n - 1` down to `n - L`. The bucket bound `(c, o) < (fp, n - L)` keeps exactly the same-fingerprint rows with `o < n - L`, and they are reversed. The rows are sorted by the full tuple (`font.rs:677` to 686), so the window and the bucket are disjoint and together form the old newest-first order, restricted to the same fingerprint beyond the window.

**Paragraphs.** The probe visits ordinals 0 to 25 through `candidate_matches` (`engine.rs:6853` to 6869). `first = partition_point((c, o) < (fp, 26))` excludes the window, and the bucket runs forward.

No Eq or context predicate runs twice. The set of Eq calls equals the old route's, because the old scan evaluates Eq only on a fingerprint match and the probe evaluates the same predicate on the same prefix. Poison recovery reaches the reset through `clear` (`font.rs:3203`, 615).

### 4. Legs

The shaping legs are reachable and computable on production fingerprints. One `shape_text` makes one memo lookup (the microscope's 32,576 lookups equal its word count). Trace length, visits and bucket membership depend only on positions and fingerprint equality, and S1 asserts distinctness. S2 should assert it too.

The boundary points are reachable as follows:

- n = 64 and 65 and n = 100 and 101 through ordinary misses.
- The S3 and P-gate edges through ordinary misses or cold layouts.
- n = 71 through the existing white-box publish pattern.

The paragraph legs depend on one lookup per body paragraph, and I found no contrary path:

- Block layout, and with it every `layout_body_paragraph` lookup, precedes the restart decisions at `engine.rs:5500` to 5640.
- Restart reuse then works on pages, not blocks.
- `matches_input_after_unchanged_fonts_ignoring_notes` (`engine.rs:3370` to 3410) does not compare the body, so a changed warm body keeps reads on.
- `fx300_paragraph_input` has no header, footer or table that could stage mid-layout.

The precondition assertion still guards this. The sort interval `[n - 1, W(n) - n]` is valid on any data, since `n - 1` is the information lower bound for distinct rows. Apart from D1, every value in section 8 matches my reproduced part F.

### 5. Supersession, evidence and HLD

The supersession table is complete for the plan and REPORT clauses this rule touches. The changed-assertion tables match the reviewed lines. The run list needs S1. The HLD 03, 08 and 12 texts are accurate and pass the prose rules. HLD 03 should carry the toolchain qualifier from S2.

### 6. The three declared equivalent sites and font.rs:3203

The single body reset is sound. Every production index drop goes through a discard body, and the fields are assigned nowhere else.

- **4906** is equivalent, because reads are off whenever it runs (`engine.rs:4832` to 4833).
- **4868** is equivalent, because the preceding pass reached 6578.
- **6578** is equivalent on success, because 4942 or 4868 follows with no lookup between.
- **`font.rs:3203`** is equivalent, because `clear` leaves `n = 0`, the gate needs `n > 24`, and the next miss inserts and resets.

The draft's list is incomplete in one direction only. 4942 is equivalent on success too (D1). The pair is distinguishable only on an erroring layout.

## Cleanup

These temporary directories were removed after confirming custody. `/private/tmp/s961-f300-amd2-check` held `check.rs` and the three outputs, byte equal to `amd2-check/`, plus rebuildable binaries. `/private/tmp/s961-f300-amd2-std197` held seven files byte equal to `amd2-check/std-1.97.1-sort/`. `/private/tmp/s961-f300-amd2-src` held Base files from `git show 6a05cd80` and hunks of the custody `FINAL-full-vs-Base-6a05cd80.diff`. Its `rev/` and `work/` files equal the reviewed blobs ede2c8fc, ed560171, 31770ef2, afd5fbef and 18826797, all rebuildable from that diff. This pass's own directory, `/private/tmp/s961-f300-amd2-rev1`, was removed too.
