# F-302, Word attachments and alternative formats, pass 4

**Reviewed**: Working binary diff from `b56dce0069acdbc190df20ee9bb2559e036b7a83`, SHA-256 `f3bb0ac38077b81842479ee727d26d39b0fe43b0f40ee0cd6ab6a623d9ba517c`. 18 tracked files, 2,782 additions and 26 deletions.
**Verdict**: FAIL. 1 defect, 0 spec/HLD mismatches, 0 smells, 0 nitpicks.

## Defects

### D4, the pinned debug WASM binding regression traps after the staged-commit refactor

`crates/rdocx-wasm/src/lib.rs:2574`, `crates/rdocx/src/document.rs:159831`, `crates/rdocx/src/document.rs:159845`, `crates/rdocx/src/document.rs:160395`, `.claude/plans/F-302-design.md:158`

The exact pinned Node debug run for `word_attachment_binding_preserves_owner_and_preview` traps with `RuntimeError: memory access out of bounds`. The normal run and the no-capture repeat both fail. The corresponding Pass 3 debug test passed. Pass 4 adds a helper that returns the reopened whole `Document` alongside the attachment and holds the staged and reopened inventories in the same nested path. Its frame is a candidate cause, pending isolation. The known installed production-package replay passed for this source. The required debug binding test still needs a source fix and a passing rerun. Keep the existing fixture and verify that the change preserves the shared-edge lifecycle checks.

## Spec/HLD mismatches

None.

## Smells

None.

## Nitpicks

None.

## Reviewed evidence and remaining gates

- D1 is closed. Staged and reopened sites are paired in physical part and source order and checked for matching resource, label, kind and site count. The reopened token map is rebuilt from live occurrences. A selected replacement and a changed key get fresh tokens, and every survivor at or after a shifted shared-edge ordinal is retired. Earlier references and independent relationships keep their tokens. Insertion, removal, and changed replacement publish only after that correspondence succeeds. Identical replacement returns the current reference without publishing. `crates/rdocx/src/document.rs:159851`, `crates/rdocx/src/document.rs:159885`, `crates/rdocx/src/document.rs:160292`
- The native RED controls reproduce stale sibling selection after both removal and relationship split on the prior source. The exact GREEN case covers first and middle removals and splits, the physical XML positions and fresh payloads, stale refusal with byte equality, and usable earlier and independent references. The other native lifecycle test keeps remove and reinsert, replace and restore, and no-op coverage. Foreign references and the paired native reopen retain their prior checks. `crates/rdocx/tests/regression_test.rs:446622`, `crates/rdocx/tests/regression_test.rs:446693`
- D2 and D3 remain closed. The 14-case native run includes the normalized shared payload and PNG rules, deterministic preview selection, direct block owner controls and unchanged diagram cases. The expanded exact installed Python case passed independently. The compared A1 through A4 and binding gates remain represented in the approved plan and HLD. The exact browser and Word replay remains separate. `.claude/plans/F-302-design.md:150`
- Prose and whitespace checks passed. The standalone shared-edge probe is retained as an active RED receipt. Only this review record was written.
