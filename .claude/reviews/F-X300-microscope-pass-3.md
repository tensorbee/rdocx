# F-X300, all aspects, pass 3

**Reviewed**: the worktree diff against Base 6a05cd80, committed eabd8b67 plus
the uncommitted tree, 8 files, +3998 -100. It is byte identical to the frozen
`FINAL-full-vs-Base-6a05cd80.diff` (sha256 632513de). Its uncommitted part is
byte identical to `FINAL-uncommitted-vs-eabd8b67.diff` (sha256 ccc787aa). The
live blobs are font.rs aecd6619, line.rs 8888fda6, engine.rs a0633071 and
document.rs 56be64c0, as frozen.

The change since pass 2 was read as two diffs: engine.rs against
`amendment-2/engine.rs.green` (9a12726a, the pass 2 blob) and font.rs against
`amendment-2/font.rs.green` (a7551b89). The second diff removes the two
test-only differences already known from pass 2. Every hunk lies in a test
module: font.rs from line 4859 and engine.rs from line 19347. Production
source is unchanged since pass 2, so the pass 2 shaping check (`reviews/mic2-shaping-check.diff`)
still applies. No build was needed for this pass, and no `/private/tmp/s961-f300-mic3-*`
directory was created.

**Contract**: `.claude/plans/F-X300-design.md` at canonical d4192062,
including INT amendment 2.

**Verdict**: 0 defects, 0 smells, 3 nitpicks

## Pass 2 findings

### S1, semantic precondition before work in the shaping legs: closed

`fx300_assert_shaping_semantics` (`crates/oxml-layout/src/font.rs:5249`)
first asserts the memo's own hit and miss deltas. It then compares returned
shapes against a fresh reference manager. The existing leg calls it at
font.rs:4912. Legs S1 to S4 call it right after `fx300_budget_manager` and
before their first trace assertion. Each later stated miss now also asserts
its miss delta: t66, t100 and t24.

RED 116 used `pass2/font.rs.shim-with-final-tests` (0d3f5067). It differs
from the final font.rs only in the production lookup, which reverts to an
eager build with no gate, probe or count. Every leg failed at the first work
assertion directly after a passing precondition:

| Leg | Failure |
|---|---|
| existing | Prelude tuple `(2016, 10635, 756, 0)` |
| S1 | Trace 0 against 2,016 |
| S2 | Trace 0 against 4,950 |
| S3 | Trace 0 against 276 |
| S4 | Trace 0 against 2,096,128 |

Runs 112 and 114 are documented as invalid in `pass2/NOTE-first-red-invalid.txt`.
GREEN 117 shows all 11 legs ok.

**The reference cannot perturb the leg's counts.**
- The helper turns tracing off before shaping the reference.
- It saves the build, sort, search and reserve-error counters and restores
  them afterwards.
- The reference is a separate `FontManager`, so the leg manager's memo,
  `scan_visits_since_drop` and hit and miss counts are untouched.
- The process-wide bundled base is already initialised by then, and the
  reference reaches no other shared observer.
- Run 112's failure is the counterexample that motivated the restore. On the
  shim, the unrestored reference moved the shared counters.

**It cannot mask a real shaping miss.**
- The hit and miss deltas are read from the leg's own manager before the
  reference exists, so a missing or extra miss fails the precondition.
- The reference shapes from a cold memo of its own, so a wrong cached shape
  in the leg manager would differ from it.
- One limit: only the first and last filled shapes are compared
  (`fx300_filled_ends`). Hits later in S2 to S4 are checked by trace only.
  Full key equality on every candidate already bounds wrong selection, so
  this is not a finding.

### S2, evidence on the final blobs: closed

**Final runs.** RUNS entries 117 to 136 record font aecd6619, line 8888fda6,
engine a0633071 and document 56be64c0 with `source_changed_during_run` false.
These are the frozen hashes.

| Run | What it shows |
|---|---|
| 118 | The `oxml-layout` suite has 162 passes |
| 119 | `rdocx-layout` has 439 passes and the one known issue424 failure |
| 123 | `rdocx` lib is 1207 passes with 2 failures, regression 577 with 9, and integration 2524 with 7 |
| 125 | The harness check reports the same 20 output deltas as at Base |
| 126 | The manifest's `entries` and `baseline_diffs` equal `hash-base-6a05cd80.json` exactly. Only `root` differs |

The 18 rdocx failures in 123 equal `pass2/prior-rdocx-failures.txt`, the list
pass 1 had already checked against Base.

**The six-group comparison.** Base runs 120 to 122 were built from
`git archive 6a05cd80` under `/private/tmp/rdocx-s961-f300-claude-base-src`.
Their logs show every crate compiling from that path. Final runs are 127 to
129.
- Sorted outcomes are identical in all three groups.
- The integration panic blocks are byte identical. The `.norm` files differ
  only in parallel output order.
- The watermark and issue424 panic sites move by 220 and 2,032 lines. That is
  exactly the number of lines inserted before them
  (`pass2/g-location-shift.txt`), and the assertion text is the same.

### Pass 2 nitpicks: closed

- HLD 03:286 to 299 is reflowed.
- `fx300_assert_cold_unread` (`crates/rdocx-layout/src/engine.rs:19353`)
  asserts an empty trace and `(0, 0, 0)` after every cold layout in P-miss,
  P-gate (both engines), P-err and P-reduce.
- Step 9 asserts per-lookup rows and sort deltas of 0 and adds them to `new`.
- The S1 tail asserts the t66 miss, the 66-visit trace and unchanged rows.
- The S2 tail asserts rows 101, the same sort and search 32.
- The restart matcher check now has a lower bound, `searches <= comparisons`
  (engine.rs:25515).
- The stale progress sections are refreshed.

## Nitpicks

- `pass2/RUNS-base.json`, the three Base runs record `build_time_source_sha256` values for the final worktree blobs (font aecd6619, engine a0633071) and `head` eabd8b67. `run.py` hashes its fixed worker paths, not the tree under `RUNPY_CWD`, so these fields do not identify what was built. The Base identity rests only on `cwd`, on the `git archive` line in `pass2/batch_base.sh` and on the compile paths in logs 120 to 122. The tree is deleted, so a one-line note beside RUNS-base.json would stop the hashes being read as final-source evidence. Run 076 has the same defect.
- `.claude/scratch/F-X300-progress.md:75` says "The shaping matcher comparison check now has a lower bound". The bound is on the restart row matcher at engine.rs:25515, not on shaping.
- `docs/hld/12-testing-strategy.md:1918` is 84 characters, the one remaining overlong added HLD line.

## Not found

- **New production code:** none since pass 2. Every remediation hunk is
  inside `#[cfg(test)]` modules.
- **`tests`:**
  - `fx300_filled_ends` is never called with an empty fill.
  - The hard-coded `(0, 0)` baseline holds, because every caller's manager
    is fresh and the existing leg's empty-text shape returns before the memo.
  - The tightened legs only add assertions, so the earlier mutant kills
    (087 to 095) remain kills against unchanged production.
- **Gates:**
  - LOCAL12 runs 132 to 134 hold exactly the twelve names, all ok.
  - Clippy 131 used `-D warnings` with all features.
  - Fmt 130 and prose 135 pass.
- **`correctness`, `panics`, `ooxml`, `structure`:** nothing new.
- **Exclusions:** final hash49 and pixel7, native, Python, WASM, timing and
  RSS riders remain pending under the plan. Production lines outside the
  pass 1, amendment and remediation deltas were not re-reviewed beyond their
  earlier scope.
