# F-X300, INT amendment 2 version 3, design contract pass 3

**Reviewed**: `~/rdocx-temp-custody-20261112/s961-f300-amendment-2/AMENDMENT.v3.md`, sha256 db5348c4cfdec16685a3c752045f1ca4e87b9d9ccca34400425e9c93662b2c99, 343 lines. I compared it line by line against version 2 (7e7eefd9). The only changes are the pin rows of section 0, the section 3.1 invariant, the section 3.2 citations, the section 3.4 probe and comment text, the toolchain qualifier and requalification step in section 4.5, the line 105 row, the section 7 run list, the P-chain kill list, the new P-err leg, the equivalent-sites paragraph, the HLD 03 sentence, the D3 closure row, the section 13 bullet and section 14.

**Source read**: the reviewed blobs, rebuilt independently in `/private/tmp/s961-f300-amd3-rev1`. `font.rs` is Base 6a05cd80 plus the font hunk of the frozen `s961-f300-claude-impl-1/pass0-FINAL-full-vs-Base-6a05cd80.diff` (sha256 54bfb6c7), which gives ede2c8fc. `engine.rs` is Base plus the engine hunk of the same diff, which gives ed560171. The unprefixed `FINAL-full-vs-Base-6a05cd80.diff` now has sha256 5f309d29, as section 0 says. Every `font.rs` and `engine.rs` line below is a line of those blobs. I checked the live worker `engine.rs` (838fb871) only to see that its paragraph discard calls are still the same twelve sites, shifted.

**Reproduction**: `amd3-check/check.rs` (4ad9ab1d) matches its digest, and `amd3-check/std-1.97.1-sort/` is byte identical to `amd2-check/std-1.97.1-sort/`. I rebuilt the check with toolchain 1.97.1 `rustc -O --edition 2024` and ran it on `git show 6a05cd80:docs/hld/08-rendering-spec.md` (1e6daae1), the worker HLD 08 (afd5fbef) and `CLAUDE.md`. Both outputs equal `out-1.97.1-base08.txt` (e091304a) and `out-1.97.1-rev08.txt` (49f3326a) except for the echoed input path on line 24. The model diff against version 2 does five things:

- adds `Site::Restart` before the tail in `cold` and `warm`, in the production order 6578, 4942, then the publishes,
- adds `warm_fail`, in which the failing paragraph looks up, is not staged, and only the tail discard runs,
- adds the P-err leg,
- adds three mutants,
- changes nothing else.

No repo build or test ran.

**Verdict**: 0 defects, 0 smells, 2 nitpicks

Every pass 2 finding is closed. P-err holds against source.

## Pass 2 findings

| Pass 2 | Status | Evidence |
|---|---|---|
| D1 tail kills | Closed | The rerun matrix kills NoResetTail and NoDiscardTail only in P-err, and NoResetRestart and NoDiscardRestart survive every leg. That matches production: `engine.rs:6578` follows the last lookup of every successful pass, and only an `Err` from `layout_transaction` skips it. The P-chain kill list no longer names the tail (`AMENDMENT.v3.md:256`). The equivalent-sites paragraph now treats 4942 and 6578 consistently (`AMENDMENT.v3.md:271`). The D3 closure is limited to asserted observables (`AMENDMENT.v3.md:305`). The rest of the matrix and every other leg value are unchanged from version 2 |
| S1 run list | Closed | Checked against every RUNS.json argv. The passing `--exact` runs naming L2 or L5 are exactly 000, 008, 010, 011 (the mutant, exit 101), 024, 033, 034, 052, 058, 065, 066 and 074. The test suites that ran L2 or L5 are exactly 001, 038, 039 and 069 (`oxml-layout`) and 042 (`rdocx-layout`). Their logs each contain one result line for the name, and run 042 is `... ok` for L5. Runs 007, 015 and 036 are `cargo check`, and 047 is `--doc`, so none of them runs either test. The Native runs 035, 067 and 075 never name L2 or L5 |
| S2 toolchain | Closed | The theorem (`AMENDMENT.v3.md:122`), the line 105 row (`:146`) and the HLD 03 sentence (`:277`) carry the pinned-toolchain qualifier. The requalification step (`:124`) names its trigger (`rust-toolchain.toml`), its owner, its diff baseline (`amd3-check/std-1.97.1-sort/`), the parts to rerun and the failure path through this plan |
| Nit 1 | Closed | `font.rs:1516` and `font.rs:1758` are the `clear()` calls (`AMENDMENT.v3.md:54`) |
| Nit 2 | Closed | Only `engine.rs:3083` says "unprepared". `font.rs:591` is kept, and the new `engine.rs:6874` to 6875 text describes the probe and the windowed bucket accurately (`AMENDMENT.v3.md:72`) |
| Nit 3 | Closed | The probe visits `min(L, n)` entries. For a directly built index with n of at most L, the bounds `(fp, n.saturating_sub(24))` and `(fp, 26)` give an empty bucket, so the route is total (`AMENDMENT.v3.md:69`) |
| Nit 4 | Closed | The invariant is stated (`AMENDMENT.v3.md:46`). It matches the only production paragraph queue mutations without their own discard, `engine.rs:4955`, 4958 and 4996, which follow 4942 with no lookup before the next layout's 4807 |

## P-err against source

**The fixture.** `engine.rs:28364` to 28385 builds a caller-font engine over bundled face 0 and a copy of face 4 whose `head.unitsPerEm` is zeroed, and registers that copy in `input.fonts`. The existing test `paragraph_cache_failure_and_eviction_remain_bounded` passes in run 042 (`logs/042-suite-rdocx-layout.log`). Its assertions (`engine.rs:28415` to 28419: `Err`, empty caches, paragraph counts (0, 1), table counts (0, 1)) show three things in a single layout:

- registering the bad face fails nothing,
- a cache-safe paragraph whose run uses `valid_family` and a table both build before the failure,
- the late paragraph fails without counting a build.

**Why registering the face fails nothing.** `load_additional_fonts` (`font.rs:1588` to 1596) returns a bool and never errors. The zero `units_per_em` is rejected only when a face is first loaded on resolution (`font.rs:3011` to 3052). That is why the cold P-err layout of D0 to D63, which never resolves `invalid_family`, has no source path to fail. The same `input.fonts` on both layouts makes `load_additional_fonts` a no-op the second time, so `font_context_changed` is false (`engine.rs:4795` to 4801). The body is not part of `matches_input_after_unchanged_fonts_ignoring_notes` (`engine.rs:3370` to 3410), so warm reads are on.

**Order inside F's paragraph.** F is cache safe like the fixture's prefix, so `layout_body_paragraph` takes the cached path rather than the early branch (`engine.rs:6806`). Its fingerprint and lookup, and with them the gate and the build, run at `engine.rs:6848` to 6903 before `layout_paragraph_with_source_and_table` (6926). The failure surfaces at `block_result?` (6947), before `paragraph_cache_builds += 1` (6949) and before any stage (6961). It then leaves `layout_transaction` through the `?` at 5148, before 6578. In `layout_inner` the `Err` arm skips the reference and note retries, and 4942 is the only discard after the lookups.

**Leg values.** The amended rule reproduces them.

- The count before F is Σ1..64 + 10 × 64 = 2,720. At the start of the 10th D63 it is 2,656, which is below B(64) = 2,688, so F is the first lookup that builds.
- F probes 26 stage-0 entries, searches P(64) = 14 and has an empty bucket.
- Trace 2,746, stage-0 2,672, old 2,784.
- 4996 retains all 64 rows, because the hits replay their font traces into `current_layout_fonts`.
- After the error, the context is unchanged (the `result.is_ok()` block at 4953 is skipped), so the following warm D0 to D63 layout reads with trace 2,080 and does not reach B(64).

**Kills.**

- The kills of a missing 4942 reset (count 2,720) and a deleted 4942 call (index of 64 rows and count 2,720) are real in production.
- The live worker's P1 remediation adds no paragraph discard on its wrapper error paths. The twelve discard calls at live `engine.rs:4537` to 7509 are the reviewed sites.

## Nitpicks

- `AMENDMENT.v3.md:262` and `AMENDMENT.v3.md:323` call "`Err`, hit delta 74, build delta 0" the precondition that F's lookup ran before the failure. Those three values are equally consistent with a failure after D63's hit and before F's lookup, for example in `paragraph_note_references` at `engine.rs:6850`. What pins the order is F's own assertions: its 26-entry probe segment, rows 64 and search 14 (`AMENDMENT.v3.md:263`). The leg still cannot pass silently, but the text should name those assertions as part of the precondition.
- The section 9 HLD 12 insertion (`AMENDMENT.v3.md:281`) lists the reset at the six seams and at permission change, but not the new error-path control. Adding "and after a layout that fails after its lookups" would keep HLD 12 complete for P-err.

## Not found

- Lemmas 1 to 3, the theorem, the exactness of both routes, the supersession table and the changed-assertion tables are unchanged from version 2 and were confirmed in pass 2. No version 3 edit touches their premises.
- The `min(L, n)` probe does not change any production value, because the gate keeps `n > L`.
- The new P-err subcase stays inside L5. It reuses the fixture's construction without modifying the existing test, and adds no name, file, binary or export.
