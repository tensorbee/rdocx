# F-X320, all aspects, pass 3

**Reviewed**: the uncommitted worker diff in `rdocx-s961-f-x320-claude`, branch `work/f-x320-claude`, claim Base 615790ca. 6 files, 1772 insertions and 41 deletions: `crates/rdocx/src/document.rs` (1739 lines changed), `crates/rdocx/src/comments.rs` (2), `crates/rdocx/tests/integration_test.rs` (8), `crates/rdocx/tests/regression_test.rs` (12), `crates/rdocx-py/tests/test_core.py` (2) and `docs/hld/04-opc-and-packaging.md` (50). `git diff 615790ca` in the worker hashes to sha256 796b9059cc3269ea1be667b8ad10247c76b63f9237b7a5551bc5146f8a4e0ae3. The worker HEAD is 615790ca and its status shows only those 6 files. The contract is `.claude/plans/F-X320-design.md` revision 5, with its INT approval and both INT clarifications (canonical 34416ebc).

**Verdict**: 0 defects, 0 smells, 3 nitpicks

Line numbers below are in the worker tree with the diff applied.

## How this pass ran

**Product code unchanged since pass 2.** The pass 2 `document.rs` was rebuilt from `git archive 615790ca` plus the custody `pass2/F-X320-impl.diff` (sha256 52f5eb25). It hashes to e2de7aa4, equal to `pass3/document.pass2.rs` and to the hash pass 2 recorded. A `diff` against the current worker `document.rs` (8c8f0156) shows changes only at lines 58853 to 60142, all inside `mod tests` (lines 58550 to 100954). The per-file diffs of `comments.rs`, `integration_test.rs`, `regression_test.rs` and `test_core.py` are byte-identical to pass 2. Only HLD 04 and the tests changed.

One export under `/private/tmp/s961-f320-mic3-fix`, made by `git archive 615790ca` with the worker diff applied by `git apply`. Every changed file compared equal to the worker tree with `cmp`. It had its own target. Toolchain 1.97.1, `--locked --offline --jobs 2`, `RUST_MIN_STACK=8388608`. A throwaway probe module was appended to `document.rs` as lib tests. The export, its target and the comparison scratch were removed with `rm -r` afterwards.

Recorded results, from runs in this pass:

- On the export, 8 passed. That covers `fx320_story_editor_writes_only_needed_namespace_declarations` (now with the four A10 pict legs), `fx320_writer_root_declarations_follow_the_writer_order`, `fx320_strip_keeps_bindings_rebound_inside_the_fragment`, the three pins and the two probes. A9c still regenerates 1189834a.
- **The pict fixtures exercise the same exception.** The writer's fixture (`:59452`) is a root binding `w`, `r` and `v`, with one paragraph holding a text run and a `w:pict` run holding a bare `v:shape`. Mine held a `v:textbox` with a text box paragraph, and the text run reads `anchor` instead of `text`. On the fix, with `edit_story_paragraph` and `add_paragraph` in both orders:
  - The writer's fixture saves 639 against 599 bytes.
  - Mine saves 740 against 700 bytes.
  - In both, the delta is 40 bytes, the length of ` xmlns:v="urn:schemas-microsoft-com:vml"`. Replacing `<w:r xmlns:v="urn:schemas-microsoft-com:vml">` with `<w:r>` in the edit-first output gives exactly the model-first output.

  So the writer's legs pin the same exception. The extra 101 bytes in mine are the text box content and the longer text, which appear in both orders.
- **The writer's retained-run declarations, against the HLD 04 exception wording.** Model saves of retained `w:pict` runs whose content uses root bindings:
  - `mc:Ignorable` on `v:shape`, `wp:docPr` in a shape, and `r:id` on `v:imagedata` each save only `xmlns:v`. `mc`, `wp` and `r` are never redeclared.
  - `w10:wrap` saves `xmlns:v` and `xmlns:w10`.
  - A run `mc:AlternateContent` with `Requires="wps"` and a `w:pict` fallback saves only `xmlns:v`. `wps`, used only as a token, is not redeclared (N1).
- The writer's pass 3 evidence was inspected:
  - The `integration` and `regression` outcome files are identical between base and fix (601 and 2540 lines).
  - `fixed-lib-full.log` reads 1218 passed, and `green.log` 8 passed.
  - `green-integration-pins.log` reads 2 passed, F-X329's 70-leg test included.
  - Harness 49 entries, prose 0 violations, fmt empty, and clippy finishes clean.
  - The M19 mutant file differs from the worker `document.rs` only by dropping `&& inherited.get(prefix) == Some(namespace)` at `:16715`. `mutant-logs/M19-no-inherited-guard.log` fails `fx320_strip_keeps_bindings_rebound_inside_the_fragment` and nothing else. The restore hash is 8c8f0156, the current worker file.
  - The Python leg was not rerun in pass 3. `test_core.py` and the product code are unchanged since pass 2, where it passed 43.

## Defects

None.

## Smells

None.

## Nitpicks

- `docs/hld/04-opc-and-packaging.md:431-432`, "each binding its content uses other than its root bindings" is slightly broader than the writer. It redeclares bindings its content uses in element and attribute names. A binding used only as an `mc` token, such as `wps` in `Requires="wps"`, is not redeclared. Observed on a retained run holding `mc:AlternateContent` with a `w:pict` fallback, which saves `<w:r xmlns:v=...>` and nothing for `wps`. "uses in an element or attribute name" would be exact.
- `crates/rdocx/src/document.rs:58891`, `fx320_item_declarations` counts `p`, `tbl` and `sdt` in any namespace, while a run counts only in the Word namespace. It is harmless today, since no saved leg holds `a:p` or `a:tbl`. Checking the Word namespace for all four would keep the counter symmetric.
- `~/rdocx-temp-custody-20261112/s961-f320-impl-1/pass3/mutant-kill-sets.txt:19` reads `M19-no-inherited-guard: none`, because the file lists only legs of the main vector. M19 does fail the dedicated strip test (`mutant-logs/M19-no-inherited-guard.log`). Naming that test on the line would keep the record from reading as a surviving mutant.

## Not found

- **contract**: every INT pass 2 clarification item is implemented.
  - S1, the HLD 04 exception, and four A10 pict legs pinning today's bytes per order (`:59492`). M18 fails the two "after add_paragraph" legs.
  - S2, the direct-call strip test (`:60095`). Each of its three guarded fragments changes under M19, and its fourth case is a positive control.
  - N1, both HLD 04 paragraphs reflowed.
  - N2, a Word-namespace run count.
- **F-X342 scope**: the HLD 04 exception (`:429-436`) names the shapes F-X342 registers: `w:pict`, `w:object`, VML group, legacy control and foreign child. It states the edit-order consequence and says F-X342 removes it. F-X342's TOC `w:tabs` case is not a run and is not stripped by the story editor, so the exception does not need to name it. Its `ns0` TOC runs fall under the stated rule, since `ns0` is not one of `w`, `r`, `mc` and `wp`.
- **The scope-stack counter** (`:58856`): it pushes a scope for each opened element, its own declarations included, pops on each end tag, skips the root through the stack depth, and resolves a run's prefix in that scope. So a default-namespace `r`, an `ns0:r` and a run carrying its own `xmlns:w` count, and `m:r` and `a:r` do not.
- **correctness, panics, ooxml, structure**: no product line changed since pass 2, where these aspects were reviewed.
- **prose**: the HLD 04 text carries no em dash or prose semicolon.
