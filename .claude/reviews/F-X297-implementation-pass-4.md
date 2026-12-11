# F-X297, implementation, pass 4

**Reviewed**: the composition of the pass 3 reviewed work onto canonical `7d950f5a2b433371231f62025612948728563ca2` (F-X294 and F-X296 integrated). Worker `/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x297-codex`, HEAD `7d950f5a`, 18 dirty files, no untracked files. `git diff 7d950f5a` hashes to `54928cf452b13ccc296f81402b18b77504815f2f66340b371b849f9d90fe6257`, equal to `/private/tmp/s961-f297-compose-1/COMPOSED.patch`. The preserved stash `f7071ebf80b91b165b4afde32b8c5d8636b2c109` holds exactly the 18 pass 3 file hashes (`bec058de...`, `0ae7b070...`, `79a8d30b...` and the rest). Affected scope: R1 to R4, the split and runs 04 to 14.
**Reviewer**: claude independent microscope subagent (author of pass 3, not of passes 1 or 2 or the composition)
**Verdict**: 0 defects, 1 smell, 9 nitpicks (whole feature)

No cargo, rustc, rustfmt or test binary was run. Read-only git was used against the worker. The split patches were applied with `patch` to copies of the canonical files under this session's scratchpad. Disclosure: one shell redirect briefly created `/tmp/x` (a function-name listing). It was deleted within the same pass. Nothing else outside this file and the scratchpad was written.

## Defects

None.

## Smells

### S1, the only composition-edited test and the other F-X294 comparison controls were not rerun on the composed bytes
`crates/rdocx/src/comparison.rs:25228`

R2 changes `fx294_r1_same_source_work_after_full_normalization`, and `comparison.rs` is one of the three Rust files where canonical and F-X297 both made changes (`comparison_input` passes `prepare_staged_package(None)` at `:3451`). The affected Native selection `/private/tmp/s961-f297-compose-1/native_selected.txt` holds 33 tests: f295, fx237, fx296 and fx297 only. The run 05 list contains nine `comparison::tests::fx294_*` tests, including the R2 test, and none was executed. Compile, clippy and fmt (runs 11, 12, 14) prove only that the call type-checks. By source the change is neutral. `None` takes the exact old path, and the test's work window opens after the flush. Still, the composed acceptance never executes the one line the resolution introduced, nor the F-X294 controls that now run through F-X297's `None` comparison input. Running the nine `comparison::tests::fx294_*` names on the existing run 04 binary (`b6c30c38...`) would close this.

## Nitpicks

Carried from pass 3. All still apply on the composed bytes, with Native line numbers shifted by the F-X296 integration:

- `crates/rdocx/src/document.rs:30634`, the receipt policy is still written out four times (`:30634`, `:30681`, `:30760`, `:30868`).
- `crates/rdocx/src/document.rs:30664`, the redundant `source.expect(...)` remains (also `:30711`, `:30790`, `:30896`).
- `crates/rdocx-py/src/document.rs:5217`, the `location.clone()` and `table.clone()` copies remain in `binding_body_lookup_addresses` (`:5210`).
- `crates/rdocx-py/src/document.rs:12275`, the boxed decline return after `pending_block` is still unexercised.
- `crates/rdocx-py/src/table.rs:2125`, the commit-first then `table_mut` order is still unpinned, and still acceptable as judged in pass 3.
- `crates/rdocx-py/src/document.rs:20817`, no control pins non-Body keys staying physical.
- `crates/rdocx-py/src/document.rs:21135`, the `cache-only-negative` pair compares two identical setups.
- `crates/rdocx-py/src/document.rs:20629`, the Related leg uses a Body-story Related handle that production does not construct.
- `crates/rdocx-py/src/document.rs:21047`, the "exactly as Base" comment covers a history that was not observed at Base.

No new nitpick. Pass 2b's D1, D2 and D3 remain closed, and pass 3 had no D or S IDs to retain.

## Not found

### Diff identity, verified independently

- For every one of the 18 files, I compared the ordered changed-line sequence of `git diff -U0 7d950f5a` (composed) with `git diff -U0 44d5c373 f7071ebf` (reviewed). All are equal, except `crates/rdocx/src/comparison.rs`, which carries exactly one extra pair: `-document.flush_to_package().unwrap()` and `+document.flush_to_package(None).unwrap()`.
- Placement, not only line content: for the seven files canonical also changed, `git merge-file` of canonical with the reviewed file over base `44d5c373` merged cleanly for Native `document.rs`, `revision.rs`, `comparison.rs`, HLD04, HLD10 and HLD12. Each composed file equals that merge, except the R2 line in `comparison.rs`. HLD03 gives one conflict, and the composed file equals the merge with the markers removed and the separator replaced by a blank line. The other 11 files are byte-identical to the reviewed bytes, and canonical did not change them.

### R1, `docs/hld/03-architecture.md:3002`

The section opens with F-X294's paragraph at `:3002`, byte-identical to canonical (ours side of the merge). It is followed by the F-X297 receipt paragraph at `:3012` and the Body-key paragraph at `:3019`, whose changed lines equal the reviewed hunk, including the trailing double blank line that the reviewed block already had. Neither paragraph describes the other's mechanism. F-X294's "No signature ... changes" sentence refers to its own comparison work and does not contradict F-X297, which changes no public signature. Keep-both is correct, and placing the integrated paragraph first is a neutral order. Run 13 prose check reports 0 violations on these bytes.

### R2, `crates/rdocx/src/comparison.rs:25228`

- `None` is correct under F-X297's caller rule (plan lines 271 to 278: every nonparticipating route passes None). It is also correct under F-X294's Input preparation row (`.claude/plans/F-X294-design.md:52`), because `None` is byte- and work-identical to the pre-F-X297 flush.
- Roster recount with an independent scan of the seven staging names in `crates/`, excluding `rpptx`, definitions and comments: base `44d5c373` 192, canonical `7d950f5a` 193 (the one new zero-argument F-X294 call), reviewed stash 202, composed 203. Composed has 185 `None` call sites and 18 others (four `saves_as` offers, seven forwarding transports, two-argument sites at `crates/rdocx/src/document.rs:29348`, `:51242` and `:51481` whose receipt argument is `None`, and four test `Some(&mut receipts)`).
- The canonical `44d5c373..7d950f5a` diff adds no other staging call and no `saves_as` call. In `document.rs` the count stays at 118 across base and canonical. No other F-X294 or F-X296 caller needed the argument.

### R3, F-X296 scanners

The canonical diff removes or changes the signatures of `direct_story_content_items`, `modeled_main_cell_route`, `scan_story_owners`, `scan_story_owners_with_special` (and `required_part` and `resolve_notes` in rpptx). No `+` line of the reviewed F-X297 diff names any of them. The only canonical-added functions that F-X297 lines call are `get_part_shared` and `new`, and those resolve to the unchanged `OpcPackage` methods (see R4). The 15 shared functions merge cleanly, with each side's edit on different lines.

### R4, PackageLookup against receipts

- `PackageLookup` (`crates/oxml-opc/src/package.rs:247`) is used in Word only inside `from_package_reusing` (`crates/rdocx/src/document.rs:28301`, `package.try_lookup()` at `:28311`). Its other consumers are in `crates/rpptx/src/lib.rs`.
- The receipt path is `saves_as` (`:28989`) to `saved_package` (`:29178`) to `staged_current_output` (`:29164`) to `prepare_staged_output` and `flush_to_package_in` (`:30566`), followed by `OpcPackage::reread`. `from_package_reusing` is reached from `reopen_staged` (`:29559`), which this chain does not call.
- The receipts call `OpcPackage::get_part_shared` (`crates/oxml-opc/src/package.rs:1032`). F-X296 changed it, and its `deterministic_part_key` (`:1450`), only by a `cfg(test)` visit counter. The pointer identity the receipts join on is unchanged. The two structures never meet.

### Split

- Applying `MECHANISM_COMPOSED.patch` (`2a7b4162...`) and then `BODY_KEY_COMPOSED.patch` (`51b4bc86...`) to the 18 canonical files reproduces all 18 worker files byte for byte.
- The mechanism-only binding `document.rs` hashes to `9da37466...`, identical to the pass 3 reviewed mechanism tree (`/private/tmp/s961-f297-remediation-1/split/mechanism`). It contains no `binding_body_lookup` or `fx297_body_lookup_keys` text.
- `BODY_KEY_COMPOSED.patch` touches only binding `document.rs`, HLD03, HLD10 and HLD12, and its 541 changed lines equal those of the reviewed `BODY_KEY.patch` in order.
- `MECHANISM_COMPOSED.patch` equals the reviewed `MECHANISM.patch` plus only the R2 pair.
- Without the Body-key half, HLD03 keeps the F-X294 paragraph and then the receipt paragraph. The Body-key half therefore stays separable.

### Runs

- **Current bytes.** Runs 04 to 14 record `changed_files_sha256_before` and `_after` equal to the current 18 file hashes, with `bytes_stable` true. Runs 01 and 02 precede the R1 redo, and run 03 ran in the split worktree. None of the three is relied on for current bytes.
- **Fresh links.** Run 04 (Native, `b6c30c38...`) and run 07 (binding, `f4a86e68...`) report `fresh: false` for the test unit and every related unit, including `rdocx` and `oxml_opc` for the binding.
- **Native.** Run 06: 33 of 33 pass, each `1 passed`. The four receipts print `ordinary=1 reference=2 debug=2`, the fallback marker is present, and the F-X296 lookup phase controls pass.
- **Binding.** Run 09: 9 of 9 pass. Run 10: the full binding lib suite passes 36 of 36 on the run 07 binary.
- **Lints.** Run 11 strict clippy for rdocx and rdocx-py, run 12 fmt and run 14 check all pass.

## Relied-on prior conclusions

- Pass 3 (`/private/tmp/s961-f297-independent-microscope-3/.claude/reviews/F-X297-implementation-pass-3.md`), whole feature at Base. Relied on for all F-X297 semantics, because the per-file changed lines are proven identical apart from R2.
- Through pass 3, pass 2 items 1, 2, 5 and pass 2b's Not found.
- Re-read in this pass: the R1 region, the R2 test, `comparison_input` staging, `saves_as` through `flush_to_package_in`, `reopen_staged`, `from_package_reusing` lookup use, `OpcPackage::get_part_shared` and `deterministic_part_key`, `PackageLookup`, and the canonical diff for staging, `saves_as` and changed signatures.

## Not completed

- The F-X294 comparison tests (S1) and the full Native rdocx lib suite were not run on the composed bytes in the evidence reviewed. Workspace tests, the hash harness and the rest of `/verify`, plus the F295 provider, F286 and final gates, remain outside this microscope.
- The semantic interaction of F-X296's fifteen shared-function edits with F-X297's `None` arguments was judged from clean merge, distinct lines and the passing selected controls. I did not re-derive F-X296's own behavior.
