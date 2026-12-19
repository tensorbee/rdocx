# F-291, all aspects, pass 2

**Reviewed**: Working diff on `work/f-291-codex` at `6a900454a7505d3349de9a3f8e20c22409b9cb40`. Thirteen files, 2,642 insertions and 39 deletions. Diff SHA-256 `4326825b1022ddf377ff4d0816c759c2bacad5dbe3bb881d84be07d8fafc51c1`.

**Implementer**: Codex, F-291 worker.

**Reviewer**: Codex, independent `close_audit` session.

**Verdict**: 1 defect, 0 smells, 0 nitpicks.

## Defects

### D2, an opaque wrapper can supply a fictitious row to the last-cell resolver

`crates/rdocx/src/revision.rs:8690`

The pass 1 mixed case now projects admitted direct cells and cells in `w:sdtContent` in physical order. The table-level census still recursively visits every wrapper and counts any Word-namespaced `tr`, including an unmodeled descendant beneath a foreign element. The accepted model only counts actual layout rows at `crates/rdocx-oxml/src/table.rs:5082`. In the resolver, the fictitious row has no recognized cell owner, so it keeps the table alive while the actual last row goes away at `crates/rdocx/src/revision.rs:6662` and `:6849`.

A read-only runtime comparison on the retained source-built pass 1 artifact used a one-row, one-cell fixed-grid table with a qualified `cellDel`. The ordinary control accepted to zero tables and kept the following paragraph. With the same direct row and an unrelated foreign wrapper containing a Word-namespaced row lookalike, the pending accepted PDF still omitted the table. Explicit acceptance reported success and serialized a `w:tbl` with no admitted row. The lookalike stayed inside the opaque wrapper. The reproduced path is unchanged in the reviewed diff: the broad row collector remains and the new row-cell census excludes the unmodeled lookalike. This is evidence from the retained artifact and source trace, not a rerun of that probe on the reviewed build.

Constrain the row census to admitted row paths, including supported cell and row controls where applicable. Handle the opaque payload atomically when a valid resolved table cannot be retained. Add a last-row control with an unrelated opaque sibling and check actual row ownership, saved XML and prior input bytes on refusal.

## Smells

Zero findings.

## Nitpicks

Zero findings.

## Acceptance evidence

- D1 is resolved. At `crates/rdocx/src/document.rs:60925`, an insertion between two runs in the same existing revision refuses before allocating or publishing. The exact scoped regression checks byte preservation and subsequent successful insertion at the wrapper exterior for both `ins` and `moveTo` at `crates/rdocx/tests/regression_test.rs:436756`.
- The original mixed-cell D2 case is resolved. At `crates/rdocx/tests/regression_test.rs:436995`, leading and trailing marked-cell removal both preserve pending and resolved paint, including a survivor inside an SDT. The saved widths are 3000 and 3800 twips and the survivor span is 2. Ordinary controls cover simultaneous insertion and deletion markers in separate cells under accept-all and reject-all. The remaining D2 path is at the enclosing table boundary.
- The worker's exact named Rust run `/private/tmp/rdocx-s99-f291/pass1-remediation-green.log` passed three cases with zero failures and its source receipt matches the reviewed digest. The native Word scalar outputs report accepted AΩD and rejected Aé界D with the same trailing paragraph and zero retained markers. This is A291-1 evidence. The full library-authored Word matrix and ordinary sprint gates remain separate.

## Not found

- Correctness and contract. No further defect identified in the reviewed text boundary refusal, positive neighboring revisions, mixed admitted-cell geometry or typed-owner refusal.
- Panics and OOXML. No additional reachable panic or property child-order issue observed in the bounded remediation. D2 identifies an ownership violation with opaque row-shaped XML.
- Tests and structure. The new regressions discriminate the pass 1 inputs. The table ownership counterexample still needs its own regression. No additional unused abstraction identified.
- Hygiene. The worker has the pass 1 review and active sprint receipts. No new unrelated untracked file was present before this report.
