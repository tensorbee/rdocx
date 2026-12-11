# F-X320, all aspects, pass 4

**Reviewed**: the uncommitted worker diff in `rdocx-s961-f-x320-claude`, branch `work/f-x320-claude`, claim Base 615790ca. 6 files, the same set as pass 3. `git diff 615790ca` in the worker hashes to sha256 512d652ad639ba19ff39c20c6ea1823a21d96a269a4d7f95bdaa3da91c17f491. The worker HEAD is 615790ca and its status shows only those 6 files. `crates/rdocx/src/document.rs` hashes to 070bdd12 and `docs/hld/04-opc-and-packaging.md` to ec121a78. The contract is `.claude/plans/F-X320-design.md` revision 5 with its INT approval and both INT clarifications.

**Verdict**: 0 defects, 0 smells, 0 nitpicks

Line numbers below are in the worker tree with the diff applied.

## How this pass ran

The pass 3 tree was rebuilt in `/private/tmp/s961-f320-mic4-cmp` from `git archive 615790ca` plus the custody `pass3/F-X320-impl.diff` (sha256 796b9059). Its `document.rs` hashes to 8c8f0156, equal to `pass4/document.pass3.rs` and to the hash pass 3 recorded. Each changed file was compared with the worker:

- `comments.rs` (793ce2d3), `integration_test.rs`, `regression_test.rs` and `test_core.py` are byte-identical to pass 3.
- `document.rs` differs only at lines 58852 to 58891, the doc comment and the item test of `fx320_item_declarations`, inside `mod tests` (from line 58550). Product code outside the tests module is byte-identical to pass 3, and no expected-vector line changed.
- HLD 04 differs only in the paragraph at lines 424 to 452.

No test was rerun. `pass4/green.log` passes 8 of 8 against `document.rs` 070bdd12 (`pass4/green-shas.txt`), with the expected vector unchanged, so a moved leg would have failed it. The comparison scratch was removed with `rm -r` afterwards.

The three pass 3 nitpicks:

- **HLD 04 wording** (`docs/hld/04-opc-and-packaging.md:431-434`). The exception now says the writer declares each binding its content uses "in an element or attribute name", other than `w`, `r`, `mc` and `wp`. It adds that a binding used only as an `mc` token, such as `wps` in `Requires`, is not declared. That matches the pass 3 observations: `v` and `w10` are redeclared, while `mc`, `wp`, `r` and the `wps` token are not. "The story editor declares none of them" matches the run strip. No line exceeds 80 columns, and the paragraph is reflowed.
- **The counter** (`crates/rdocx/src/document.rs:58890-58891`). `p`, `tbl`, `sdt` and `r` now all count only when their prefix resolves to the Word namespace in the element's own scope. The doc comment (`:58852-58854`) says so and names `m:r`, `a:r` and `a:p`. GREEN passes with the unchanged expected vector, so no leg moved.
- **The M19 record.** `pass4/NOTE.md` records that `pass3/mutant-kill-sets.txt:19` lists only main-vector legs and that M19 fails the dedicated strip test. The pass 3 file is left unchanged (19 lines). `pass4/mutant-logs/M19-no-inherited-guard.log` fails `fx320_strip_keeps_bindings_rebound_inside_the_fragment` again. `M18-no-run-strip.log` fails the main test and the strip test's control case. Both restore to 070bdd12 (`pass4/mutant-restore.txt`).

Also inspected: `pass4/prose.log` 0 violations, `fmt.log` empty, `clippy.log` finishes clean, and `green-integration-pins.log` covers the F-X329 and A9b pins.

## Defects

None.

## Smells

None.

## Nitpicks

None.

## Not found

- **contract**: every finding from passes 1 to 3 is closed. The pass 4 changes are confined to test code and HLD 04 text.
- **correctness, panics, ooxml, structure**: no product line changed since pass 3, which reviewed product code unchanged from pass 2.
- **tests**: the counter change narrows what is counted and moves no leg. M18 and M19 still fail.
- **prose**: the HLD 04 paragraph carries no em dash or prose semicolon.
