# F394 A12 Q2378 method correction, pass 2

Independent affected review of Root's one-line correction. Read the successor HANDOVER first, preserved METHOD1 handover and prior independent method pass1. This pass reuses that assessment for unchanged method behavior. It does not repeat or award a new verdict on the unrelated wheel, installer, clock, audit or phase machinery.

Defects: 0. Smells: 0. Nitpicks: 0.

## Affected source and constructor closure

The executable diff is exactly one line at `.claude/scratch/F-X394-current-readiness-reconciliation1-20261129/A12-INSTALLED-SUBJECT-CONTROL-PREPARATION2-Q2378-20261204/SUBJECT.py:116`. It obtains the existing last row's physical cell count only for Table.add_row with a nonzero already observed row count. The original operation remains at117, and the unchanged assertion at141 checks both row-count growth and returned physical cell count. Exact inverse replacement recovers the complete original SUBJECT. No original target, call or assertion changes.

The operand matches both actual binding routes. Main-document add_row invokes add_empty_table_row at `crates/rdocx-py/src/table.rs:1192`, which calls the existing native table.add_row at `crates/rdocx/src/document.rs:45326`. The related-story route calls the same constructor at `crates/rdocx-py/src/table.rs:1198`. That constructor iterates last.cells and appends one new cell for each physical old cell at `crates/rdocx/src/table.rs:1799` and1808. It preserves each span separately, so logical grid width would be a different operand.

The supported collection APIs expose the same quantity. RowCollection normalizes negative indices at `crates/rdocx-py/src/table.rs:1465`, using the existing negative-index rule at `crates/rdocx-py/src/lib.rs:32`. CellCollection length reaches native Row.cell_count at `crates/rdocx-py/src/table.rs:1838`, whose implementation is physical cells.len at `crates/rdocx/src/table.rs:3068`. Its cached path also counts physical row.cells entries, acquired at `crates/rdocx-py/src/document.rs:5148` and returned by cached_table_rows at10931. The cached and fallback paths therefore do not expand grid spans into extra physical cells.

When before_rows is zero, the conditional expression skips rows[-1]. The original call still runs and retains its original topology or no-row refusal at `crates/rdocx/src/table.rs:1776`. The correction adds no empty-row indexing failure before that call. This resolves the prior Table.columns finding without a new product API, changed expected result or accepted verifier error.

## Preservation and custody

Independently authenticated all47 successor manifest members and48 unready-manifest members. Manifest6336 bytes SHA-256 ba63c41b4452baa8e7412404005d1df6cbcbba0d8ed9c90addbb73f2d6c7a856. SUBJECT14005 bytes SHA-256 6f7dcac66ae31766dbe3d06a43747cf66f5fd8c806494e5c9bacde1f4fce7fe8. The preserved original SUBJECT and full one-line forward/inverse are consistent.

All three other scripts are byte exact to METHOD1. SUBJECT's CALLS, slots and ordinals ASTs remain exact. Thus the unchanged20-row/max60 operation protocol, original open/save/held/current/returned/reopen assertions and original clock AST remain under the prior independent assessment. Their concrete boundaries remain at `.claude/scratch/F-X394-current-readiness-reconciliation1-20261129/A12-INSTALLED-SUBJECT-CONTROL-PREPARATION2-Q2378-20261204/PROTOCOL.md:41` and49. No broader subject, timing or lifecycle acceptance is awarded here.

The three frozen tracked metadata snapshots only append the identical1822-byte Q2378 registration. PINS changes only the canonical plan entry. The actual native table/document and binding table/lib source bytes and modes match the completed release producer PRODUCT-INPUTS. Documentary release-wheel metadata, original public/synthetic scripts, REQUEST, protocol and operational bindings are byte exact to METHOD1. No wheel, executable or installed payload was opened.

Operational readiness and grants remain false/null at `.claude/scratch/F-X394-current-readiness-reconciliation1-20261129/A12-INSTALLED-SUBJECT-CONTROL-PREPARATION2-Q2378-20261204/FINALIZATION.json:2`. Fresh current tracked metadata with product equality to the actual release producer is still required by PROTOCOL.md27. Source custody does not supply an installed, semantic, route, quiet-window, timing, threshold, provider or whole-feature result.

No helper import, product execution, installer, Cargo, formatter, target, process, network or resource action occurred. Python AST parsing and source/metadata comparisons only. Only this review file was written. Review ENDED, no remediation or execution authority.
