# F-X357 obsolete-wrapper repair, pass 1

**Reviewed:** Immutable worker357 `.claude/scratch/F-X357-Q1277-Q1278-source1-20261128`, bare-list manifest `e730b1b964350a0413464589c16cd784320d17d728a3961be35aff1b2c73305d`, all 28 members authenticated. Six full before/after pairs and their physical forward/inverse diffs were inspected. This is the changed-source successor to ended inventory `b2d3d6d2`, not a fresh runtime assessment.

**Verdict:** 0 defects, 0 smells, 0 nitpicks. Q1277/Q1278 source correction is supported. Compilation and warning closure remain unclaimed.

## Exact removal scope

The diff removes exactly the fourteen private or crate-private forwarding definitions listed in the ended inventory. Lower document removes only the two unused section parser forwards and CT_PageBorders's unused writer forward (`lower-document.rs.before:12319`, line 12662 and line 13592). Styles removes exactly its eight unused forwarding functions (`lower-styles.rs.before:5627`, lines 6042, 6052, 6379, 6870, 7039, 7797 and 8065). Lower table removes only CT_TrPr and CT_TcPr's unused crate-private prefix-only forwards (`lower-table.rs.before:2220`, line 2914). The numbering compatibility forward is removed at `lower-numbering.rs.before:1906`.

The deleted bodies contain only forwarding calls with explicit existing default operands. Actual observed parser/writer implementations, their ordinary None branches, decoding, namespace/owner logic, copy order and error handling are unchanged. Other concrete types' same-named methods remain. Public CT_TrPr/CT_TcPr::from_xml functions and the owner-binding readers remain. No public API, trait, module, cfg or lint suppression is added or removed.

## Genuine callers and Native borrow

The two numbering-module test calls now invoke existing `parse_scoped_rpr_with_observation` with the same raw input, prefixes, owner bindings and consumer None, plus explicit ordinary=None (`lower-numbering.rs.after:7860`, line 7875). The two run-properties test calls make the same change at `lower-run_properties.rs.after:5234` and line 5264. This is precisely the path previously selected by the removed wrapper. All actual assertions and fixtures remain unchanged. The current styles-observer core still receives styles=None through the existing observation function, preserving old test behavior and source custody.

Native changes only `seed.application_properties.as_deref()` to `as_ref()` in the constructor test at `native-document.rs.after:106531`. Independent whole-image comparison after reversing that one expression reproduces the complete before-image. This borrows the actual AppProperties value expected by the existing constructor rather than requiring an unavailable Deref implementation. No Native shipping code or error/result ordering changes.

## Binding and applicability

The five lower before-images match Source3 exactly: lower document `4a5c02f1`, numbering `24d3c475`, run_properties `f4cad82c`, styles `2265a789` and table `f3256d4f`. The source after-images are respectively `ca211927`, `c1a4ffcc`, `45bf572f`, `df258da1` and `86707697`. Native moves from `c9905e06` to `46a030d7`. Full identities remain authenticated in the packet manifest and proof.

Prior lower Native34 evidence retains source applicability through exact unchanged real implementations, unchanged test assertions and behaviorally identical forwarding operands. That is an applicability statement, not a repeated execution or an actual Native36 outcome. Native35's failed LIB, missing artifact, fourteen unvisited dependent stages and thirteen warning records remain preserved. The present review establishes neither successful compilation nor actual warnings-as-errors closure.

Only this report was written. No source, compiler, runner, product, target, Source-provider or stopped-work operation occurred. Native consumer qualification, meaningful sensitivity, full microscope, scoped and final acceptance remain pending.

END. Review-only lease released.
