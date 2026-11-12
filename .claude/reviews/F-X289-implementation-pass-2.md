# F-X289, implementation, pass 2

**Reviewed**: this is an affected pass for the S1 remediation. Delta `/private/tmp/s961-f289-s1-fix-1/S1.patch` touches only `crates/rdocx/src/field.rs`. The worker diff for field.rs is now 880 insertions and 19 deletions, at sha256 f38afc82c3436ec147a8b3618ca239feea33b5852f4ba10d9067157a2604fe0d. The pass 1 base `00-field.rs.before` is 3b1e0296...f139df143, which equals pass 1. These files are unchanged and confirmed by hash: document.rs 25fe5841...c4f2d65b1d, test_core.py faee3736...c18e9, and all six HLD files. I read `S1.patch`, the two RED sources compared against the base and the final file, RUNS.json, the outputs of runs 01, 02, 07 and 08, and the stderr of checks 03 and 09. I also read the full `rebuild_toc_reporting_rebuilt` body in the worker.

**Reviewer**: claude independent microscope subagent

**Verdict**: 0 defects, 0 smells, 2 nitpicks

## Defects

None.

## Smells

None. S1 is closed (see below).

## Nitpicks

- `crates/rdocx/src/document.rs:3014`, retained from pass 1 and still applicable because document.rs is unchanged. The private `scan` helper carries `probe` and `advance` parameters that exist only for the cfg(test) observer, and production discards them at :3018.
- `crates/rdocx-py/tests/test_core.py:19193`, retained from pass 1 and still applicable because the file is unchanged. The outside-styles regex can absorb a self-closing `w:style` into the next match. That can only cause a false failure.

## S1 closure

`crates/rdocx/src/field.rs:3416` now commits the converted candidate only when the inner `rebuild_toc_reporting_rebuilt` reports `rebuilt` (:3417). In every other case it falls through to the old simple-owner report built from the outer `diagnostics`, and the receiver stays untouched. Both reachable no-rebuild shapes now return false.

- **All-None return.** `if toc_fields.iter().all(Option::is_none)` (:3442) returns false with no commit, so the outer path discards `normalized`.
- **Converted but no complex span.** The inner `toc_spans.is_empty()` branch runs. Outer admission required exactly one simple diagnostic, and conversion removed it. So the inner `simple_heading_toc_edit` sees no sole diagnostic, returns None, and the branch returns false. A second conversion or recursion is impossible.
- **Errors** still propagate through `?` before any commit, so atomicity is unchanged.

`true` is returned only after `self.commit_staged_mutation(completed)` on the final path (:3699) or after a committed converted owner.

## Other return paths

- **Bookmark-rename branch (:3539).** It still commits `renamed` unconditionally, exactly as before. It then returns the inner outcome, so the flag reflects the real inner rebuild.
- **Rename reached inside a converted inner run.** The rename is committed only into `normalized`. If the innermost run were to report false, the outer path would discard `normalized`, which is the correct atomic result. For a top-level call the flag is dropped.
- **Public `rebuild_toc` (:3391).** It maps the result to `report`, so the public signature, report values and commit behaviour of every non-converted path are identical to the old code.
- **Other callers.** There are four textual references to the private function: the definition, the public wrapper, the converted path and the rename path.

## Seam

`FORCE_TOC_KEEP_STORED` (:2757) lives in the existing `#[cfg(test)] thread_local!` block. Its only use is a `#[cfg(test)]` shadowing `let` at :10546. Without cfg(test), `let outcome = evaluator.evaluate_field(...)` followed by `match outcome` is equivalent to the old inline match, so the seam has no production effect.

The justification holds. As established in pass 1, admission accepts only an explicit valid o range with argument-free h and z, and lock is false or absent. All of those map to `FieldOutcome::TableOfContents` in `evaluate_toc`, so no input reaches the refusal branch. A refusal seam is the only way to exercise the guard. It is reset right after the call, and libtest runs each test on its own thread.

## Test discrimination

The RED sources 01 and 02 are the pass 1 base plus only the seam and the new test. The base production code, including the unconditional outer commit, is untouched, as the diff against `00-field.rs.before` confirms. Both runs exited 101.

- **Run 02** failed at `contains("STORED")`. This is the old lossy commit replacing the cached owner, which is exactly the S1 behaviour.
- **Run 01** placed the report assertion first and failed because the forced inner diagnostic leaked in place of the retained simple diagnostic.
- **Final test** (`issue289_simple_toc_conversion_commits_only_an_actually_rebuilt_owner`, :24166) asserts unchanged main part bytes, model and complete package, plus the exact retained simple report. It then runs a same-receiver positive control after the reset (1 entry, no diagnostic, cache replaced, title `Heading`). That control proves the seam is the only cause of the decline.
- **Green and checks.** GREEN run 07 passed. Batch run 08 passed all issue289, styles_append and toc tests, apart from the pre-existing release-mode ignore. Check 03 and strict clippy 09 exited 0. Format check 06 exited 0 after the recorded rustfmt apply in run 05.

## Not found

No issues in correctness, contract, panics, ooxml, tests or structure for the delta. There is no new file, module, trait, public API or flag. The private bool-tuple helper replaces the body without adding a wrapper layer.

## Not completed

This reviewer ran nothing. The receipts were consumed as recorded. The pass 1 not-completed items remain open: the original four through installed Python, Native and CLI after the change, the hash qualification of the seven conditional styles keys, F286 composition, the labelled behaviour commit and the final union gates.
