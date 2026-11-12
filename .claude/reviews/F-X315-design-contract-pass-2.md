# F-X315, design contract, pass 2

**Reviewed**: `/private/tmp/s961-f315-design-1/F-X315-design.md`, draft revision 2, sha256 c6b1e73c301a6043656a538d4232b26ba3c16a30201aaf1ed8131e3628f12f74. Compared line by line with revision 1 (`F-X315-design.rev1.md`, 9f110acc).
**Reviewer**: claude, independent of the author. No build, test or scan was run. `git diff --quiet 43d1ab5f HEAD -- crates docs/hld` is clean, so the product pins are current.
**Verdict**: 0 defects, 0 smells, 1 nitpick

## Scope of change

The revision 1 to revision 2 diff touches only these lines:
- **`:10-11`:** a new revision note.
- **`:79`:** the Error value sentence, which now records the Q-S961-INT-20 decision.
- **`:120`:** the A3 support cell.
- **`:141`:** the fixture paragraph.
- **`:145-146`:** a new A0 row, and A1 (b) gains `<w:tblPr/>`.
- **`:152`:** A0 added to the controls list.
- **`:171`:** the rejected-alternative wording for Q-S961-INT-20.
- **`:179`:** the test plan row now covers "A0 to A4".
- **`:220`:** Contract closure.
- **`:224`, `:229-230`:** the Q-ID header note and the Q-S961-INT-20 and Q-S961-INT-21 rows.

No product source pin, placement, error order, mutant, re-pin, HLD text or risk-routing line changed.

## Pass 1 findings

| ID | Status | Evidence |
|---|---|---|
| S1, the `urn:exhaustion` fixture was never shown to save or reopen | Closed | `:141` now pushes an External hyperlink relationship, A0 (`:145`) proves the fixture saves and reopens before any merge leg, and the citation at `:120` now names the probe that actually saved it (`run_exhaustion_inventory.py:43-44`, saves at `:52` and `:59`). See below |
| N1, A1 (b) table without `<w:tblPr/>` | Closed | `:146` reads `<w:tbl><w:tblPr/><w:tblGrid>...` |
| N2, Q-S961-INT-20 still open | Closed | `:79`, `:171`, `:220` and `:229` record decision A, the unprefixed error. `:230` records Q-S961-INT-21 as an out-of-scope candidate defect |

## Requested checks

### The External relationship struct shape is valid

`oxml_opc::relationship::Relationship` has exactly the public fields `id: String`, `rel_type: String`, `target: String` and `target_mode: Option<String>` (`crates/oxml-opc/src/relationship.rs:136-141`).

The fixture literal at `:141` sets all four. It is the same shape `add_external_relationship_checked` pushes onto `get_or_create_part_rels(owner).items` (`crates/rdocx/src/document.rs:32071-32078`), with `target_mode: Some("External".to_owned())`.

The direct push to `items` bypasses the private `next_id` and `source` fields of `Relationships` (`relationship.rs:145-150`). Production code pushes the same way, and the fixture then goes through `write_to` and `Document::from_bytes`, which rebuilds from bytes.

Inside `mod tests`, both `oxml_opc::relationship::Relationship { .. }` (`document.rs:67064`, `:77090`, `:77115`) and `rel_types::HYPERLINK` (`:67935`, `:74240`) are already used, so the literal compiles on the predecessor.

### A0, A1 (c) and A3 (a) now hold

**The fixture is the one the F-X313 probe saved.** It is the relationship `run_exhaustion_inventory.py:43-44` injects. That probe saved each probed document with `to_bytes()` before and after the call (`:52`, `:59`).

**A staged reopen is proven on it.** The F-X313 log records `Document.set_hyperlink_url body link (in place)` on this exhausted fixture as returned with changed bytes (`/private/tmp/s961-f313-design-1/logs/exhaustion-inventory-fixed.json`). That route publishes through `prepare_and_reopen_staged` (`document.rs:39093`), the same staged reopen `mail_merge_rich` runs at `field.rs:4873`. So the reopen that A1 (c) record 1 and A3 (a) need is now demonstrated on this exact fixture shape, not only inferred.

**A0 makes a failure explicit.** It runs first and turns any remaining fixture failure into an explicit fixture message, so A1 (c) can no longer fail for an unrelated reason unnoticed.

**A1 (c) and A3 (a) stand as stated.**
- **A1 (c):** record 1 (text) reopens, then record 2 meets the image admission. That is a panic on the predecessor and `EXHAUSTED` on the fixed source.
- **A3 (a):** the text-only merge returns.

**The other legs are unaffected by the switch.** The relationship admission depends only on the owner's ids, not on the type or mode of `rId4294967295` (`reserve_relationship_id_checked` and `ensure_relationship_capacity`, `document.rs:6392-6414`, `:6502-6518`). A2 (d) and A3 (b) still meet the same errors. A4 uses no exhausted relationship.

## Nitpicks

- `F-X315-design.md:145`. A0 calls `template.to_bytes()`, which takes `&mut self` (`document.rs:29567`). Run on the same body-`Logo` template that A1 (a) and A1 (d) then merge, it would require a `mut` binding and would leave that template saved once before those legs. That is harmless, because each leg reads its "before" bytes after A0 and both trees do the same. But A0 is cleaner on its own twin built from the same bytes, so the merge legs see a template in exactly the state `Document::from_bytes` produced.

## New findings

None beyond the nitpick.
- **Decisions.** The two recorded decisions match the INT's. Q-S961-INT-20 is A, the unprefixed error. Q-S961-INT-21 is out of scope, an open candidate defect.
- **Q-S961-INT-21 independence.** The sections legs still use one record, so they stay independent of it.
- **Pass 1 verifications still stand.** The inventory, placement and order, atomicity, `catch_unwind` RED, mutants M1 to M5, re-pin list, HLD 04 and 10 text and risk routing are unchanged from revision 1.
