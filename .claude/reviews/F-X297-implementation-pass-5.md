# F-X297, implementation, pass 5

**Reviewed**: affected scope S1 from pass 4 only, plus the carried whole-feature verdict. Worker `/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x297-codex`, HEAD `7d950f5a2b433371231f62025612948728563ca2`, 18 modified files and nothing else in status. `git diff 7d950f5a` still hashes to `54928cf452b13ccc296f81402b18b77504815f2f66340b371b849f9d90fe6257`, which equals `COMPOSED.patch`. Receipt: `/private/tmp/s961-f297-compose-1/runs/15-native-fx294`.
**Reviewer**: claude independent microscope subagent (author of passes 3 and 4, not of passes 1 or 2, the composition or run 15)
**Verdict**: 0 defects, 0 smells, 9 nitpicks (whole feature)

No cargo, rustc, rustfmt or test binary was run by this reviewer. Only read-only git and file hashing were used. Nothing outside this file was written.

## Defects

None.

## Smells

None. Pass 4 S1 is closed (see below).

## Nitpicks

These are carried unchanged from pass 4, which carried them from pass 3. The composed bytes are identical, so every citation still holds.

- `crates/rdocx/src/document.rs:30634`, the receipt policy is written out four times (`:30634`, `:30681`, `:30760`, `:30868`).
- `crates/rdocx/src/document.rs:30664`, the redundant `source.expect(...)` remains (also `:30711`, `:30790`, `:30896`).
- `crates/rdocx-py/src/document.rs:5217`, the `location.clone()` and `table.clone()` copies remain in `binding_body_lookup_addresses`.
- `crates/rdocx-py/src/document.rs:12275`, the boxed decline return after `pending_block` is unexercised.
- `crates/rdocx-py/src/table.rs:2125`, the commit-first then `table_mut` order is unpinned. This is acceptable, because pinning it would need a new Native observation API.
- `crates/rdocx-py/src/document.rs:20817`, no control pins non-Body keys staying physical.
- `crates/rdocx-py/src/document.rs:21135`, the `cache-only-negative` pair compares two identical setups.
- `crates/rdocx-py/src/document.rs:20629`, the Related leg uses a Body-story Related handle that production does not construct.
- `crates/rdocx-py/src/document.rs:21047`, the "exactly as Base" comment covers a history that was not observed at Base.

## Not found

### S1 closure, verified

- **Binary identity.** The executable at `/private/tmp/rdocx-s961-f297-claude-remediation-target-1/debug/deps/rdocx-7672d1452ef7f379` and the run 04 copy `runs/04-native-build/test-binary` both hash to `b6c30c38afa3125ca31cd61166c81c9f3df521d2863e5340f790c4b359c0a031`, matching `exe.sha256` and `RESULT.json`. Run 04 reported that unit `fresh: false`.
- **Selection.** `names.txt` equals byte for byte the nine `fx294` entries in the run 05 `--list` output of the same binary. The selection therefore contains exactly the binary's nine `comparison::tests::fx294_*` tests, including `fx294_r1_same_source_work_after_full_normalization`.
- **Outcomes.** Each `case-0` to `case-8` stdout names its own test with `... ok` and reports `1 passed. 0 failed. 0 ignored. 0 measured. 1156 filtered out` (punctuation adapted). No stderr contains a panic. The stdout SHA-256 prefixes equal the `RESULT.json` rows. All exits are 0. The recorded argv shape is one name per process with `--exact`.
- **Bytes.** The 18 current worker file hashes equal run 04's `changed_files_sha256_after` exactly. Runs 04 to 15 therefore all apply to the current bytes.

### Whole feature

Everything else carries from pass 4 unchanged:

- R1 placement is byte-exact.
- R2 `None` is correct, and the roster is 203.
- R3 and R4 show no interaction between F-X297 and the F-X296 scanners or `PackageLookup`.
- Split separability is reproduced.
- Runs 04 to 14 pass: Native 33 of 33, binding 9 of 9, full binding suite 36 of 36, and clippy, fmt, prose and check.

Pass 3's whole-feature findings carry as well. D1, D2 and D3 from pass 2b remain closed. The case 9 diagnosis, the fx237 reference adaptation and the two acknowledged gaps were judged acceptable.

## Relied-on prior conclusions

- Pass 4 (`F-X297-implementation-pass-4.md` in this directory) for R1 to R4, split and runs 04 to 14. Its subject bytes are proven unchanged here by the 18 file hashes and the composed diff hash.
- Pass 3 for the whole feature at Base, and through it pass 2 items 1, 2, 5 and pass 2b's Not found.

## Not completed

- The full Native rdocx lib suite (about 1157 tests) has not been run on the composed bytes in the evidence reviewed. Workspace tests, the hash harness and the remaining `/verify` gate, the F295 provider and F286 obligations, and the final gates remain outside this microscope and are still due.
