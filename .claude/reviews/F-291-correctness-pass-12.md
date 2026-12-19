# F-291, correctness, pass 12

**Reviewed**: Working diff on `work/f-291-codex` at `1cf4896c59e1b4fc27ea015085b29bd14bd0de1e`. Eight files, 1,207 insertions and 53 deletions. Diff SHA-256 `acbbf4a11e5e026613cee00c8c695c5ca769bdea0636b298389821831ea0033d`.

**Implementer**: Codex, F-291 worker.

**Reviewer**: Codex, independent `close_audit` session.

**Verdict**: 3 defects, 0 smells, 0 nitpicks.

## Defects

### D1, competing direct table property history passes the full-grid guard

`crates/rdocx/src/revision.rs:2215`

The shared predicate tests structural marks inside direct rows and cells. It skips `tblPr` entirely. New full-grid authoring calls it at `crates/rdocx/src/document.rs:2340`, and imported group qualification calls the same predicate at `crates/rdocx/src/revision.rs:2457`. The geometry proof checks row slots and grids, so it does not supply the missing table-level guard.

The exact installed build accepted full-grid insertion in a directly owned table with a pending `tblPrChange` ID 70. It returned six new IDs 71 through 76 with ID 70 still active on the same table. An ordinary table control produced IDs 0 through 5. Refuse or otherwise prove the compatibility of competing direct property history before publishing or qualifying the group. Keep separate-table and unrelated inline revision controls.

### D2, copy admission duplicates an unmodeled Word-namespaced subtree

`crates/rdocx/src/revision.rs:2126`

The pending row is copied twice. The safety walk rejects foreign namespaces and a subset of known owned names and attributes, but an unmodeled node using the Word namespace passes when it carries none of those attributes. The test therefore establishes neither modeled ownership nor copy-safe structural custody for that payload.

Using the exact installed build, I placed a byte-preserved opaque Word-namespaced leaf in the source paragraph of the row to be copied. The input save contained one exact occurrence. Full-grid authoring succeeded and the pending document contained two exact occurrences, one in each physical copy. Keep a positive typed formatting control and refuse a row whose opaque payload cannot be qualified across pending saves and both resolutions.

### D3, the installed Python regression does not reach the new refusal witness

`crates/rdocx-py/tests/test_core.py:29098`

The test imports individual symbols at line 29010 but references `rdocx.RdocxError` without binding `rdocx`. The exact installed run reaches the exception context after successful ordinary edits of both copies and stops with `NameError`. Fix the test import and rerun the exact installed case to observe both tracked edit refusals, byte identity and subsequent resolution.

## Smells

Zero findings.

## Nitpicks

Zero findings.

## Evidence

- The true Base Rust and installed Python receipts fail the new insertion at the earlier adjacent-span refusal. The current named run `/private/tmp/rdocx-s99-f291-grid/pending-copy-rust.log` passes all three cases. Affected strict Clippy also passed. The installed Python suite has the failure documented above. My two product probes and the independent ordinary scalar probe used wheel `9bfca3bf746687cdbbfb8e1f131d436c8f04515d12425a414d8b99bb19316afb`. In the positive scalar probe, both pending rows retained all six revision IDs and selected acceptance resolved the six.
- The scoped Rust tests cover both selected directions for the constituent IDs, bulk resolution, render agreement for the accepted projection, edge insertion, unrelated inline and opaque grid revisions elsewhere, and overlapping direct row refusal. The retained imported native smoke also resolves each constituent in both directions. These successes leave the new D1 and D2 inputs uncovered.
- I recomputed the current regenerated input and local output hashes and both retained Word output hashes against `native-rdocx-grid-first-results.json`. Both matching directions retain body order, text, cell widths, spans and zero surviving markers. The SDK 3.0.1 logs contain eight rows with zero errors for the supplied Word outputs and separate property control, and eight rows with zero errors for the tracked/generated snapshots under Office 2019 and 2021. The regenerated exact body case supports that native comparison. It supplies no native proof for arbitrary nested or related owners, whose scoped routes and refusal gates remain subject to the approved contract and final verification.
- The reviewed worktree had no unrelated untracked entries. The scratch directory holds current Base, exact candidate, prior diagnostic and native receipts for the active gate. No verification or compiler run was started by this review.

## Not found

No additional finding identified in the inspected first/last width split arithmetic, qualified selected-ID expansion, or compatible pending scalar edit behavior. The final sprint oracle and full union are still pending.
