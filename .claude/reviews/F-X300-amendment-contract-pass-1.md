# F-X300, INT amendment 2 (miss path amortization), design contract pass 1

**Reviewed**: `~/rdocx-temp-custody-20261112/s961-f300-amendment-2/AMENDMENT.md`, sha256 28641d9b0f62e0c785b0f74bfaa8a1abbda09c7bedfcbfe3d03ea0bfa507b6e3, 37 lines.

**Contract read**: `.claude/plans/F-X300-design.md` (539 lines), every `.claude/reviews/F-X300-*` contract review, the adopted whole REPORT `.claude/scratch/S96.1-design-inputs/f-x300/whole-contract-provider-closure-1/REPORT.md` (sha256 abc7bc80), `CLAUDE.md`, `.claude/commands/design.md` and microscope pass 1 (`s961-f300-claude-impl-1/reviews/F-X300-microscope-pass-1.md`, sha256 9319986b, with `mic1-shaping-check.diff`, sha256 1d2ec974).

**Source read**: worker `rdocx-s961-f-x300-claude`, read only. `crates/oxml-layout/src/font.rs` is the reviewed blob ede2c8fc. The worker `crates/rdocx-layout/src/engine.rs` changed at 21:31 after the amendment was drafted (now 943097a3, an in-progress P1 remediation under `s961-f300-claude-impl-1/remediation-1`). So every `engine.rs` test line below cites the reviewed blob ed560171, reconstructed from Base 6a05cd80 plus the engine hunk of the frozen `FINAL-full-vs-Base-6a05cd80.diff` into `/private/tmp/s961-f300-amd-check/reviewed/engine.rs`. Production lines cited in `engine.rs` are identical in both blobs. In the current worker file the cited test lines sit 30 lines lower, for example the `38` assertion is at 19012.

**Discriminating check**: one standalone program, `/private/tmp/s961-f300-amd-check/check.rs`, compiled with toolchain 1.97.1 `rustc -O --edition 2024` (no cargo, no repo build). It counts the actual `sort_unstable_by` comparisons on `(u64, usize)` rows with hashed fingerprints, 20 seeds per size, and the worst case of the two `partition_point` calls the production lookup makes. Output, verbatim in the relevant columns:

```text
n=7    T=3  T*n=21    build_rows+mean_sort=22    nlog2n=20    search_worst_two_pp=8  bound_2ceil_log2(n+1)=6
n=12   T=4  T*n=48    build_rows+mean_sort=54    nlog2n=43    search_worst_two_pp=10 bound_2ceil_log2(n+1)=8
n=64   T=7  T*n=448   build_rows+mean_sort=453   nlog2n=384   search_worst_two_pp=14 bound_2ceil_log2(n+1)=14
n=100  T=7  T*n=700   build_rows+mean_sort=769   nlog2n=664   search_worst_two_pp=16 bound_2ceil_log2(n+1)=14
n=1000 T=10 T*n=10000 build_rows+mean_sort=11228 nlog2n=9966  search_worst_two_pp=22 bound_2ceil_log2(n+1)=20
n=2047 T=11 T*n=22517 build_rows+mean_sort=25336 nlog2n=22516 search_worst_two_pp=24 bound_2ceil_log2(n+1)=22
n=2048 T=12 T*n=24576 build_rows+mean_sort=25250 nlog2n=22528 search_worst_two_pp=24 bound_2ceil_log2(n+1)=24
n=4095 T=12 T*n=49140 build_rows+mean_sort=54918 nlog2n=49139 search_worst_two_pp=26 bound_2ceil_log2(n+1)=24
n=4096 T=13 T*n=53248 build_rows+mean_sort=54874 nlog2n=49152 search_worst_two_pp=26 bound_2ceil_log2(n+1)=26
```

The microscope's own production numbers agree. Its 10,869 builds were one each at n = 1 to 2047 and 8,822 at n = 2048 (that reproduces its 20,163,584 build rows exactly). Their summed n log2 n is 220,286,650 against 227,072,539 counted sort comparisons, a ratio of 1.031.

**Verdict**: 7 defects, 4 smells, 2 nitpicks

## Defects

### D1, the 2x bound is false, because the scans that precede a build are hits, not full n scans
`AMENDMENT.md:20`, `crates/oxml-layout/src/font.rs:3264`, `crates/oxml-layout/src/font.rs:3283`, `crates/oxml-layout/src/font.rs:692`, `crates/oxml-layout/src/font.rs:3244`, `crates/rdocx-layout/src/engine.rs:6897`, `crates/rdocx-layout/src/engine.rs:6961`, `crates/rdocx-layout/src/engine.rs:7344`

The bound charges the `T(n)` pre-build scans at `n` visits each and concludes that the build "costs no more than the scans already spent". That premise does not hold for either memo. In shaping, every successful miss inserts (font.rs:3283) and `insert` drops the index first (font.rs:692). So between two drops every lookup except possibly the last is a hit, and a newest-first hit costs its position from the back (font.rs:3244 to 3262), as little as 1 visit. In the paragraph memo every cacheable miss stages (engine.rs:6961) and staging drops (engine.rs:7344), so again the scans before a build are hits, each costing its oldest-first position plus one (engine.rs:6897 to 6901).

Counterexample on the shaping memo at n = 2048 (`T = 12`). Repeat a cycle of 13 lookups of the newest text followed by one new text. Old route per cycle: 13 visits for the hits plus 2,048 for the full miss scan, 2,061. Amended route: 12 scans of 1 visit, then at lookup 13 a build of 2,048 rows and about 23,200 sort comparisons (measured mean 25,250 including rows), plus two searches of 24 comparisons for lookups 13 and 14. About 25,300 per cycle, roughly 12 times the old route, not 2 times. In general one phase can add up to a full build, `n + S(n)`, above the old work, and the ratio approaches `log2 n + 1`.

The inequality is also wrong under its own premise. `T(n) * n >= n log2 n` omits the `n` build rows, and the sort does more than `n log2 n` comparisons. The check above gives build plus sort above `T(n) * n` at n = 1000, 2047, 2048, 4095 and 4096, for example 25,250 against 24,576 at 2048 and 54,874 against 53,248 at 4096. For n not a power of two the gap is larger even with an ideal sort, for example n = 7 gives `T * n = 21` against `n + n log2 n = 26.7`.

The amendment's headline claim, "at most about twice the old route plus `O(k log n)` searches", and the replacement reading of the visit promise both depend on this. A correct rule needs either a different trigger, such as building only when the accumulated actual scan visits since the last drop reach a declared budget that bounds the real build work (for example `n * (ceil(log2(n + 1)) + 2)`, which every measured mean and max above satisfies, with the test asserting actual build work against that budget), or an honest weaker bound of old work plus at most one build per drop.

### D2, the lookup-heavy search bound fails on correct code for every n that is not a power of two
`AMENDMENT.md:26`, `crates/oxml-layout/src/font.rs:3211`, `crates/oxml-layout/src/font.rs:3221`, `crates/rdocx-layout/src/engine.rs:6882`, `crates/rdocx-layout/src/engine.rs:6887`, `crates/rdocx-layout/src/engine.rs:18898`

Each production lookup runs two `partition_point` calls. On toolchain 1.97.1 each costs `ceil(log2 n) + 1` comparisons, so a lookup costs `2 * (ceil(log2 n) + 1)`. That exceeds the amendment's `2 * ceil(log2(n + 1))` whenever n is not a power of two: 10 against 8 at n = 12, 12 against 10 at n = 19, 16 against 14 at n = 100, 24 against 22 at n = 2047 (check above). The reviewed L5 already encodes the true cost, `searched <= 12 * 2 * 5` for n = 12 (engine.rs:18898). L5's natural fixtures are n = 12 and n = 19 (engine.rs:18874 and engine.rs:18930), so the new leg would go RED on a correct implementation, or pass only by choosing n = 64 or 2048, which proves nothing about the formula.

### D3, neither the threshold value nor the reset sites are discriminated, so the rule's own mutants survive
`AMENDMENT.md:13`, `AMENDMENT.md:15`, `AMENDMENT.md:25`, `AMENDMENT.md:26`, `AMENDMENT.md:28`

The miss-dominated leg alternates one lookup with one insert, so the counter never exceeds 1 before a reset. It therefore passes for every threshold of at least 1. The lookup-heavy leg asserts only that the index is "built once" somewhere in `T(n) + 8` lookups. These mutants pass both legs and the work control: a constant threshold 1 or 2, an off-by-one (`>` instead of `>=`), a threshold computed from a different `n`, and a counter reset only in `insert` or only in `stage_paragraph_cache_entry` while `clear` (font.rs:614), `retain_current_fonts` (font.rs:2330), poison recovery (font.rs:3203), permission (font.rs:1512, engine.rs:4517), source rebuild (font.rs:1753), the layout start and tail (engine.rs:4807, engine.rs:4942), reference and note retries (engine.rs:4868, engine.rs:4906), restart replacement (engine.rs:6578) and the table and part seams (engine.rs:7378, 7405, 7443, 7479) keep a stale count. A stale count only causes an early build, which is exactly the work the amendment exists to bound.

The two named mutants do go RED as claimed. `T(n) = 0` builds at the first lookup after each insert and fails "never built". Never-build fails "built once". The contract needs an exact build-point assertion (no build after exactly `T(n)` scan lookups, a build at lookup `T(n) + 1`, at two values of n, one not a power of two) and a reset assertion through each drop site (bring the counter to `T(n)`, drop through the site, then `T(n)` more lookups build nothing).

### D4, "every other row, subcase, mutant and gate is unchanged" is false, and the invalidated evidence is not named
`AMENDMENT.md:29`, `crates/oxml-layout/src/font.rs:4869`, `crates/oxml-layout/src/font.rs:4876`, `crates/oxml-layout/src/font.rs:4930`, `crates/oxml-layout/src/font.rs:4964`, `crates/oxml-layout/src/font.rs:5064`, `crates/rdocx-layout/src/engine.rs:18895`, `crates/rdocx-layout/src/engine.rs:18974`, `crates/rdocx-layout/src/engine.rs:18979`

The approved subcases as implemented assume the first lookup after a drop builds. Under the amendment these go RED on a correct implementation. In L2, one lookup after a discard expects 64 build rows (font.rs:4869) and a `Some` index (font.rs:4876). The reserve-refusal subcase expects `Some(empty)` after each of two lookups and one reserve error (font.rs:4930, font.rs:4935), but with `T(64) = 7` no reserve is attempted. The alias subcase unwraps the index after one lookup (font.rs:4964). The retain subcase expects `Some` after one miss and one hit (font.rs:5064). In L5, subcase 1 expects a trace of exactly 12 rows (engine.rs:18895), but the first `T(12) = 4` lookups now scan and trace 10 rows. Subcase 2 asserts no fingerprint-miss visit (engine.rs:18974 to 18978) and an exact trace length (engine.rs:18979), but the first `T(19) = 5` lookups now produce stage-0 visits.

The L5 subcase 2 assertion is also the discriminator of the slice E RED (run 006 failed at "fingerprint-miss visits 88" under `E-RED-overlay.diff`, per the microscope's slice evidence). The amended GREEN would now fail that same assertion, so the E RED and GREEN pair stops discriminating the old scan from the new route. `.claude/commands/design.md:158` to 162 requires a contract change to name the observations it invalidates and keep the rest. The amendment must list these subcases and the E RED as re-derived, and say what replaces "no fingerprint-miss visit" as the old-scan discriminator.

### D5, the supersession declarations name the wrong line and omit adopted clauses the rule changes
`AMENDMENT.md:7`, `AMENDMENT.md:20`, `.claude/plans/F-X300-design.md:104`, `.claude/plans/F-X300-design.md:105`, `.claude/plans/F-X300-design.md:379`, `.claude/plans/F-X300-design.md:389`, `.claude/plans/F-X300-design.md:461`, `.claude/plans/F-X300-design.md:493`, `.claude/plans/F-X300-design.md:508`

The amendment says line 104 requires a real visit reduction and replaces "the reading of line 104". Line 104 is the shaping regression row, "Actual source-based RED then exact output GREEN". The visit promise is line 105, "Real visit reduction and no authority loss", which the microscope also cites (plan:105). As written the supersession attaches to the wrong row and leaves line 105 standing.

It also omits these clauses, which the rule changes and an implementer will read as still binding.

- Line 461 adopts the whole REPORT, whose REPORT:44 says "On lookup build from current immutable queue", meaning the first lookup. The amendment changes that to lookup `T(n) + 1`.
- Line 379 defines None as "unprepared". After the amendment None also means "deliberately scanning below threshold", and the declined `Some(empty)` state needs a stated relation to the counter (see S2).
- Lines 389 to 390 say whole-Engine transfer "carries unchanged index/queue together". With a counter the carried state is index, queue and counter. That is harmless because the receiver's next layout drops at engine.rs:4807, but the clause must name the counter or say it is reset.
- Lines 493 to 494 order semantics before "actual build/sort/search counts". The new legs add scan visit counts and a mixed work formula, so the ordering clause must cover them.
- Line 508 forbids "an invented observed-max threshold". An unvalued "named small constant `c`" chosen to make a stream pass is that (see D6).

Lines 380 to 382 (Eq order and selection), 384 to 388 (charges and the drop rule), 455 to 457 (restart row worklist) and the twelve-name roster at 459 to 477 do not conflict. The amendment keeps the names and adds no test.

### D6, the work control formula is not well defined
`AMENDMENT.md:27`

`total_new_work <= 2 * old_scan_visits + c * lookups * ceil(log2(n + 1))` has four gaps. First, `c` has no value and no source derivation, which line 508 forbids. Second, on a "mixed stream" n changes with every shaping insert, so `lookups * ceil(log2(n + 1))` has no single value. It should be a sum over lookups of the per-lookup cost at that lookup's n, or use the cap. Third, `old_scan_visits` is defined only as "computed by the test". The computable definition is, per lookup, the first full-match position in old order (newest-first from the back for shaping, oldest-first from the front plus one for paragraphs) or the current n on a miss. For paragraphs that has to come from the trace inside one `layout` call, because the test cannot run between lookups. Fourth, given D1, no small `c` holds on a hit-heavy stream: the counterexample needs `c >= 126` at n = 2048. So the control either fails on correct code or holds only on a chosen stream.

### D7, the HLD impact names only HLD 08, while HLD 12 and HLD 03 would become false
`AMENDMENT.md:33`, `.claude/plans/F-X300-design.md:113`, `.claude/plans/F-X300-design.md:115`, worker `docs/hld/12-testing-strategy.md:1891`, worker `docs/hld/12-testing-strategy.md:1894`, worker `docs/hld/03-architecture.md:277`

The worker's HLD 12 says the paragraph-index control "requires the old trace order, the oldest success and no fingerprint-miss visit" (12:1891 to 1894). The amendment makes the first `T(n)` lookups scan with fingerprint-miss visits, so that sentence becomes false, and the two regimes and the work control are testing strategy, which plan line 115 assigns to HLD 12 ("actual visits"). The worker's HLD 03 lifecycle paragraph (03:277 to 282) states when the index is dropped and that a declined index keeps the scan. When it is built is the same lifecycle fact and belongs beside it, under plan line 113. HLD 08 (plan line 114) is acceptable for the one sentence on route choice, but it is not sufficient. The `## HLD impact` list is machine-consumed, so the omission would leave HLD 12 wrong after completion.

## Smells

### S1, the paragraph miss-dominated leg does not match how the paragraph memo mutates
`AMENDMENT.md:25`, `crates/rdocx-layout/src/engine.rs:4833`, `crates/rdocx-layout/src/engine.rs:6870`, `crates/rdocx-layout/src/engine.rs:6952`, `crates/rdocx-layout/src/engine.rs:7340`

"Alternating lookup-miss and insert steps" is a shaping concept. A cold layout performs no paragraph lookup at all, because reads are off until the retained context matches (engine.rs:4833, engine.rs:6870). Within a layout the indexed queue never changes. A miss stages into the pending queue (engine.rs:7340 to 7362) and only the drop links it to the index. A miss whose font trace is absent stages nothing and drops nothing (engine.rs:6952). The paragraph leg should say: a warm layout over a retained queue of n, at least 64 changed cacheable paragraphs, each a full n scan followed by a stage drop, and n is the retained `paragraph_cache.len()`, not including pending rows.

### S2, "absent" and "from then until the next drop" ignore the declined state
`AMENDMENT.md:14`, `AMENDMENT.md:15`, `crates/oxml-layout/src/font.rs:634`, `crates/oxml-layout/src/font.rs:653`, `crates/rdocx-layout/src/engine.rs:7250`, `crates/rdocx-layout/src/engine.rs:7262`

`prepare_*` stores `Some(empty)` when it declines, and every later lookup keeps the scan with no retry until a drop. So rule 3's "lookups use the binary search" is false after a decline, and rule 2's "absent" is ambiguous between None and `Some(empty)`. State that only None counts, that a declined build is attempted once per phase as today, and whether the counter still increments while declined.

### S3, the counter and gate locations are not pinned
`AMENDMENT.md:13`, `AMENDMENT.md:15`, `crates/oxml-layout/src/font.rs:625`, `crates/rdocx-layout/src/engine.rs:7189`, `crates/oxml-layout/src/font.rs:3208`, `crates/rdocx-layout/src/engine.rs:6872`, `crates/oxml-layout/src/font.rs:5037`, `crates/rdocx-layout/src/engine.rs:19073`

"Reset to 0 wherever the index is dropped" is complete only if the reset lives inside `discard_lookup_index` and `discard_paragraph_lookup_index`. Every production drop goes through those two bodies or through `ShapingMemo::clear`, which calls the first. A per-call-site reset would need 15 edits (3 in font.rs, 12 in engine.rs) and invites the D3 mutant. Likewise the gate must sit at the two production callers (font.rs:3208, engine.rs:6872), not inside `prepare_*`. L2 and L5 call `prepare_*` directly to set up their seam and headroom subcases (font.rs:5037, engine.rs:19011, engine.rs:19073). A gate inside `prepare_*` would silently turn those into no-ops.

### S4, the affected running worker is not named and no revision acknowledgment is required
`AMENDMENT.md:3`, `.claude/commands/design.md:159`

The worker `rdocx-s961-f-x300-claude` changed `engine.rs` at 21:31, after this draft (21:27). It has a P1 RED snapshot under `s961-f300-claude-impl-1/remediation-1`. The design closure pass requires a contract change to name affected running workers and require the `/implement-feature` revision acknowledgment before they continue. The amendment says only that "the writer implements it".

## Nitpicks

- `AMENDMENT.md:7`, `engine.rs:18982` is correct only for the reviewed blob ed560171. The live worker file has moved it to 19012. Pin the blob next to the line.
- `AMENDMENT.md:13`, the name `scan_lookups_since_mutation` is inaccurate. The counter resets at drops that mutate no indexed queue, such as table and part staging (engine.rs:7405, engine.rs:7479) and restart replacement (engine.rs:6578). `scan_lookups_since_drop` says what it counts.

## Questions answered

1. **Bound.** Incorrect (D1). The sort's actual comparisons are about 1.03 n log2 n, not at most n log2 n. The build rows are omitted from the inequality. The pre-build scans are hits whose cost can be 1, not n. The per-memo n is right in kind: the shaping queue length up to 2048, and the retained paragraph queue up to 4096, which is fixed within one layout. The paragraph cost model matters more for S1 than for the bound.
2. **Selection and output.** Preserved. Both routes already exist in the reviewed source, because a declined index uses the scan. The index route visits the same-fingerprint ordinals in reverse for shaping (font.rs:3231) and forward for paragraphs (engine.rs:6892 to 6895), through the same Eq-then-context closure (engine.rs:6853 to 6869). The scan route evaluates Eq only on a fingerprint match. So the first success and the ordered Eq set are identical. Poison recovery calls `clear`, which drops (font.rs:3203). The build always reads the current queue, so no stale index is repaired. The lazy rule only changes which route runs, and no mutation occurs between a drop and the deferred build without its own drop, so headroom at build time is the phase's headroom.
3. **Resets and transfer.** Rule 1 is complete only if the reset is placed in the two discard bodies (S3). Nothing in production builds outside the two lookup callers. Whole-Engine transfer moves the counter with the index and queue, and the receiver drops at engine.rs:4807, so no stale count crosses a transfer. The plan text still needs to say so (D5). Restart replacement drops at engine.rs:6578 before the owner rows change at reviewed engine.rs:6670.
4. **Acceptance.** The named mutants go RED. The threshold value and the reset sites are not discriminated (D3). The search bound is wrong (D2). The work formula is not well defined (D6). Existing subcases and the E RED are invalidated without being named (D4).
5. **Conflicts.** Wrong supersession target, line 104 for 105, plus REPORT:44 via line 461, and lines 379, 389 to 390, 493 to 494 and 508 (D5). No conflict with 380 to 388, 455 to 457 or the roster at 459 to 477.
6. **HLD target.** Incomplete (D7).
