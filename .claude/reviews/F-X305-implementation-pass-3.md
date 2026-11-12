# F-X305, implementation, pass 3

**Reviewed**: affected pass over `git -C /Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x305-claude diff` against Base 7d950f5a, after the pass 2 remediation. 17 tracked files, 2708 insertions and 159 deletions. No untracked files. The current diff hashes to `b3daab39a6cae3c51cb37efcd346856480cf158a5398f339f21580deac60455f`, identical to `/private/tmp/s961-f305-impl-1/FEATURE.patch`. Changed since pass 2:

| File | Lines | sha256 |
|---|---|---|
| `crates/oxml-pdf/src/lib.rs` | 1713 | `89a76261238b5e2f21292dba87a9748ec0bbc5f805d12c7e1eb471a53c3eba9f` |
| `crates/oxml-pdf/src/font.rs` | 1574 | `200f68070eee53d17b2d68bb66d53a6e3c252e308c235c06beb88d2220934853` |
| `crates/oxml-pdf/src/writer.rs` | 4405 | `d5c0efb37171f21374d1b5f486baeaadc76a4ecb23f2663f5a3c1b307598ca93` |
| `crates/oxml-pdf/src/raster.rs` | 3462 | `ff0d3772aad5fd06ada63a09a6919159fbbe5cb9eaeb5c2689341b67faaf79ee` |
| `docs/hld/12-testing-strategy.md` | 5540 | `45b360d4327ca029381ffcdf20076cd33081f3b0e8af38c7d2cabd8b099153a4` |

Manifests, plan and HLD 03, 08, 10 and 15 are unchanged. Receipts read: runs 84 to 111 in `RUNS.json` and `OUTCOMES.json`, `changed_sha256.json` and `stderr` build lines for runs 96 to 111, stdout of the mutation runs 94 and 95, the four mutant diffs, `final4.sh`, the seven `final4-*` dump sets with their manifests, and the pass 2 source snapshots `mutation-backup/writer.rs` (4a7bcc03), `lib.rs.pass2-before` (b9beadfd) and `mutation-backup/font.rs`.

**Reviewer**: claude independent microscope subagent
**Verdict**: 0 defects, 0 smells, 5 nitpicks

## Disposition of pass 2

- **S4, closed.** `fx305_window_violations` (`lib.rs:1321`) now compares observations, not identities.
  - `live` tracks every completed result, caller or worker, until its serial consumer ends.
  - `lib.rs:1377` requires the per-stage live peak to equal exactly two results whose bytes are the largest recorded pair sum, or one result without the feature.
  - `lib.rs:1335` requires `max_active` to equal the window, and `lib.rs:1393` requires the held byte peak to equal one worker result.
  - These can fail. Mutant M4b (`mutant-m4b-hold-later-into-next-window.diff`) keeps exact output bytes, yet run 94 reports `max_held 2`, `max_held_at_start 1`, a live peak of `(3, 3108)` against `(2, 2088)`, and `max_held_bytes 2112 != 1076`.
  - HLD 12 lines 171 to 180 describe exactly these predicates and keep the "buffer capacities, not allocator, RSS or peak-memory evidence" label. The tautological "no whole-document intermediate retention" assertions are gone.
- **S5, closed.** `fx305_job` attributes each held result to its pair (`lib.rs:300`). `max_held_at_start` now counts only results held from another pair, so a worker finishing before its own caller partner starts no longer counts, which removes the race.
  - The test-only partner gate (`lib.rs:258` to `lib.rs:270`) makes a worker wait until the caller's job-start count passes the snapshot taken before spawn. With the stall on the first earlier job, both jobs of that pair are then active at once, so `max_active == 2` is exact (`lib.rs:1335`).
  - The gate does not mask the wrong implementations:
    - A never-parallel build has no worker, so it fails the worker-count and `max_active` predicates.
    - A join-before-earlier build leaves the gate waiting for a caller start that cannot happen before the join, so it times out. Mutant M5b (`mutant-m5b-join-before-earlier.diff`) is RED in run 95 with `max_active 1 != 2` and `gate_timeouts 4`.
  - Green runs 96 to 102 include the `gate_timeouts == 0` check (`lib.rs:1339`), and five feature-on repetitions are green.
- **N4, closed.** The test is now `fx305_variable_instance_and_regular_face_pair_with_composite_or_variable_neighbours` (`font.rs:1474`). At `font.rs:1486` to `font.rs:1511` it reads Carlito's `head`, `loca` and `glyf` and asserts that é, ï, Å and å shape to a glyph with `numberOfContours < 0`, which agrees with my pass 2 read. HLD 12 lines 159 to 162 now state which job runs where.
- **N5, closed.** Mutant diffs M4, M4b, M5 and M5b are kept beside the receipts.
- **Retained**: N1, N2 and N3 below.

## Shipping-code check

The writer's claim holds. Comparing `writer.rs` against the pass 2 snapshot `mutation-backup/writer.rs` shows only six changed lines: three `crate::fx305_probe()` calls became `crate::fx305_pair_probe()` and three `crate::fx305_install(probe, true)` calls became `crate::fx305_install_worker(probe)`. `font.rs` differs from its pass 2 snapshot only at the same two call sites (`font.rs:488`, `font.rs:494`) plus the test module. `lib.rs` differs from `lib.rs.pass2-before` only from line 119 onward, where every item is inside the probe region or `mod tests`. Lines 1 to 118, including `two_job_window` and `worker_builder`, are unchanged.

I checked every call site in all six pair functions (`font.rs:479`, `writer.rs:1312`, `writer.rs:1364`, `writer.rs:1449`, `raster.rs:186`, `raster.rs:316`). Each probe statement is preceded by `#[cfg(test)]` on the line before. The two job-body hook blocks at `writer.rs:1298` and `raster.rs:169` are `#[cfg(test)]` blocks.

The definitions are gated too:
- `fx305_pair_probe` (`lib.rs:239`) and `fx305_install_worker` (`lib.rs:252`) are `#[cfg(all(test, feature = "parallel", not(target_arch = "wasm32")))]`.
- `Fx305Probe`, `Fx305State`, the thread-local slot and every other hook are `#[cfg(test)]`.
- `partner_gate` is a field of the `cfg(test)` `Fx305Probe`, and its only reader is the gated `fx305_install_worker`.

`cfg(test)` is set only when `oxml-pdf`'s own unit-test binary is compiled. Release builds, downstream crates, integration tests and the bindings compile none of these items, so the gate, the stall and both `wait_timeout_while` calls (`lib.rs:262`, `lib.rs:317`) cannot exist, block, wait or reorder anything outside that binary. Without `cfg(test)` each pair function is the same spawn, earlier on caller, catch, join, resume sequence reviewed in pass 1. No feature flag or environment variable reaches the probe.

## Defects

None.

## Smells

None.

## Nitpicks

- N1 `crates/oxml-pdf/src/writer.rs:1347`, `deflate_job` keeps an `ordinal` probe key discarded at `writer.rs:1351`, and `decode_job` does the same at `writer.rs:1434`. Retained.
- N2 `crates/oxml-pdf/src/raster.rs:302`, the guarded TIFF `unreachable!` in `page_image_job`. Retained.
- N3 `crates/oxml-pdf/src/writer.rs:1312`, the join, catch and resume policy is written in six pair functions, as the plan permits. Retained.
- N6 `crates/oxml-pdf/src/lib.rs:300`, a caller job with no pair of its own takes `state.pairs`, the latest pair, as its own. A result wrongly held from that pair into a following unpaired caller job would therefore not count in `max_held_at_start`. Its live peak of two results could also stay within the pair bound. The bounded fixture has eight paired pages and no unpaired raster or page job, so nothing is masked today. A future fixture with an odd job count would weaken the check.
- N7 `docs/hld/12-testing-strategy.md:155`, the earlier sentence still says the stalled control proves "no job started while a result is pending". The precise pair-aware statement is at line 177, "no job starts while a result from another pair is held". The two sentences describe the same control with different strength.

## Not found

- **Fresh builds on the final bytes.** Runs 96 to 111 all record `lib.rs` 89a76261, `font.rs` 200f6807, `writer.rs` d5c0efb3 and `raster.rs` ff0d3772, equal to the worktree.
  - Run 96 logs `Compiling oxml-pdf` for the off binary `oxml_pdf-b2cbb89bab4af7b4`, and run 98 logs it for the on binary `oxml_pdf-b9e08201c3c9ed7c`. Runs 97 and 99 to 104 reuse those binaries.
  - `final4.sh` runs no predecessor tree, and the RUNS.json start times run in order from 02:47:54 to 02:50:30. No stale artifact can intervene, unlike runs 50 to 53.
  - Runs 105, 106 and 108 to 111 log a fresh `Checking oxml-pdf`.
  - The mutant runs 94 and 95 precede run 96, and the restored `raster.rs` matches `mutation-backup-p2/SHA256.final` (ff0d3772).
- **Dumps.** All seven `final4-*` sets (two off, five on) contain 19 files, match their manifests, and are byte-identical to the predecessor `pre2-off` set and every earlier set.
- **Activation.** The worker-flag predicates still reject a never-parallel build, as predecessor run 49 showed, and the gated stalled control now also rejects join-before-earlier deterministically.
- **Earlier closures.** S1 to S3 from pass 1 and the group-page and held-layout nitpicks are untouched by this round. Production behaviour is unchanged since pass 1, apart from the gated hooks.
- **Prose.** `scripts/prose_check.py` reports 0 violations on HLD 12 and the progress file.

## Not completed

- The final pass 3 controls were not rerun on the predecessor tree. The never-parallel RED evidence is run 49 with the pass 2 controls, plus the M5b mutant.
- The rdocx and rpptx carrier runs were not repeated in the final set. Pass 2 runs 76 to 79 remain applicable because the changes since then compile only under `oxml-pdf`'s own `cfg(test)`.
- Still final evidence, as before: path-export atomicity, installed wheels, CLIs, integrated hash and pixel gates, and memory and timing qualification.
