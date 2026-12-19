# F-291, all aspects, pass 3

**Reviewed**: Working diff on `work/f-291-codex` at `6a900454a7505d3349de9a3f8e20c22409b9cb40`. Thirteen files, 2,725 insertions and 43 deletions. Diff SHA-256 `8f55488dea3d1d652843ce756f43e9d9ba62051b8d12c733ac1833f5fd9d5557`.

**Implementer**: Codex, F-291 worker.

**Reviewer**: Codex, independent `close_audit` session.

**Verdict**: 1 defect, 0 smells, 0 nitpicks.

## Defects

### D2, the cell cascade still discards an unrelated opaque sibling inside a row

`crates/rdocx/src/revision.rs:6659`

When every admitted cell is selected for removal, the resolver drops the whole row at line 6665. The new opaque guard at line 6855 covers an enclosing table's children when the table itself would be removed. It never covers the row's own opaque siblings. The shared physical census at line 8536 correctly does not count a foreign element as a cell. XML custody still matters once the last admitted cell is gone.

I reproduced this on the fresh installed wheel for the reviewed source. A two-row table contained one qualified cell deletion in its first row, with a foreign `x:opaque` sibling carrying `x:keep="exact"` beside that cell. The second row was ordinary. Accepting the selected ID returned 1 and retained the table and second row. The exact foreign element disappeared from the saved XML. The same selection successfully removed an ordinary first row in the positive control. The original pass 2 table-level opaque input on this wheel refused with byte-identical package state. A secondary probe also lost a foreign extension child retained inside the property record of the last disappearing table. That reaches the explicit property-shell exceptions at `crates/rdocx/src/revision.rs:8700`.

Apply opaque custody before cascading last-cell removal across each enclosing owner that would disappear. Preserve related legacy behavior and retain the successful ordinary row and table controls. Test the surviving-table case under selected resolution and confirm package and revision inventory atomicity on refusal.

## Smells

Zero findings.

## Nitpicks

Zero findings.

## Acceptance evidence

- D1 stays resolved. The exact named suite retained the inner-boundary refusal and the neighboring insertion for imported insertion and move-to revisions.
- The original mixed direct and SDT geometry stays resolved. Passing controls cover leading and trailing marked cells, occupied column order, absolute width and span, and matching pending and resolved paint.
- The table-level D2 counterexample from pass 2 is resolved. `crates/rdocx/tests/regression_test.rs:437033` proves ordinary last-table removal, atomic rejection when an opaque table child blocks the cascade, persistence of both IDs after failure, exact opaque bytes when accepting an unrelated paragraph ID, and atomic rejection when selecting only the cell marker. The prior installed runtime RED left zero admitted rows. The reviewed installed runtime now refuses.
- Exact scoped Rust regression results in `/private/tmp/rdocx-s99-f291/pass2-remediation-green.log` were three passes and zero failures. The affected strict Clippy and installed binding smoke and typing receipts are retained. Qualified native scalar and terminal text receipts stay applicable to unchanged text logic. Final authored Word structural and whole-paragraph qualification and integrated sprint gates remain separate.

## Not found

- Correctness and contract. No other issue found in the reviewed ordinary last-row/table removal and unrelated selection controls. D2 remains at the row boundary.
- Panics and OOXML. No additional reachable panic or child-order issue identified in the bounded remediation. The remaining concern is loss of opaque XML.
- Tests and structure. The new table-level tests discriminate the previous failure and preserve the ordinary behavior. The row-cascade case still requires a focused regression. No additional unused abstraction identified.
- Hygiene. The only observed untracked worktree files were the prior two required review records. The worker and Word temporary directories hold current evidence for open gates.
