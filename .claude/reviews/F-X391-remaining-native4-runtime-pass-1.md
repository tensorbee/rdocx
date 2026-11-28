# F391 remaining Native4 runtime pass 1

Defects: 2, both in tests. Smells: 0. Nitpicks: 0. No product defect demonstrated.

Reviewed immutable worker391 source5 and actual `.claude/scratch/F-X391-remaining-native4-results-20261128`. Independently authenticated all 165 runtime payloads against manifest `11bfc66f2b30d7680f60b1f782651c4b13c51706c79295533460ff168327e514`. Source5 comparison is `00847c59aeb5e0a47e0b69318958e1baf9b7c3e6d6f8f250c174840f10b95dfa`, with the production/revision applicability recorded in source pass `265fa2bd` preserved. Source citations below name `crates/rdocx/src/comparison.rs` as represented by source5 `comparison.rs.fixed`, not later live edits.

All 19 actual children have matching start/receipt/results identities and direct waits. LIB and nine exact positive catalogues exited zero. Eight bodies exited zero and BODY8 exited 101. All 40 initial, per-child PRE/POST and final source records preserve the same 239 rows, membership and external configuration pins. The real compiler artifact is fresh=false, with stable before/after SHA `c88ab3355a6390bef1ca5fbb47f8a8f1c264ab3dd56d1c317478742a77be25aa`, 218947976 bytes. No target or executable was queried during review.

## D1, Q1250: legacy orphan fixture puts the reference beyond the inspected sibling

The new fixture inserts the collapsed B pair immediately after the opening paragraph, ahead of the leading text run (`crates/rdocx/src/comparison.rs:32836`). Its common producer places that text run before revision 100, which contains the actual footnote reference (`comparison.rs:32933`). The existing legacy association inspects only the sibling immediately after the two endpoints, then searches within that sibling (`comparison.rs:5367`). Here it correctly finds no reference in the leading text run.

Actual BODY8 reaches and passes ownerNone, then fails the next assertion expecting body.reference Some(2) (`comparison.rs:32843`, `comparison.rs:32844`). The recorded result is None versus Some(2), not a public-resolution failure (`F-X391-remaining-native4-results-20261128/BODY8.stderr:106`, `BODY8.RECEIPT.json:4`). Ordinary-owner exclusion, reject_all, count two, retained payload and empty-pending assertions below that line are unvisited.

Repair the fixture by placing the collapsed pair immediately before the actual admitted reference-containing sibling, using its qualified owner/physical position. Preserve the ownerNone assertion and lack of a matching N owner. A legacy neighboring reference is not positive owner binding and supplies no P/D/O topology authority. Retain the genuine untracked baseline payload, ordinary-proof exclusion, count, save/reopen and part/payload assertions. Do not weaken the expected reference or change association policy. The corrected control still needs its own actual qualification.

## D2, Q1251: three unused part bindings remain in the test cohort

The actual LIB compiler JSON records unused variable `part` at `comparison.rs:32351`, `comparison.rs:32445` and `comparison.rs:32831` (`F-X391-remaining-native4-results-20261128/LIB.stdout:235`, `LIB.stdout:236`, `LIB.stdout:237`). These compile as warnings in this batch but remain incompatible with the required strict warning gate. Use each binding for a meaningful retained-part assertion where applicable or remove the unused binding without changing inputs or predicates. No strict run or strict failure is claimed here.

## Actual qualified scope

- BODY1: all 28 private grammar cases complete with no failures, seven qualifying and 21 declining. M has two physical note occurrences and the two-paragraph M control has four. These are private source-qualifier observations, not public or native admission of every constructed string (`BODY1.stderr:813`).
- BODY2: all six real public reference-domain cases complete. Zero-reference, signed -7 and explicit-normal alias owners retire. Opaque-header and unwrapped references retain owners and one reference. Opposite outer direction retains its owner after three resolutions with zero remaining references (`BODY2.stderr:1737`).
- BODY3: all three complete-ancestry cases pass. All-wrappers resolves three and removes the owner. Author/date partial cases resolve two and retain owner plus revision 200 (`BODY3.stderr:784`).
- BODY4: a committed first removal remains after the actual later header refusal, `cannot remove the final paragraph mark`. Immediate serialized input is unchanged on refusal, with pending 102 and 501 (`BODY4.stderr:371`, `comparison.rs:32443`).
- BODY5: the N-lost marked unit actually binds owner 2 while its N marker is absent and selection is false. An ordinary shape is available, yet the marked owner is excluded and the no-match operation preserves exact bytes (`BODY5.stderr:165`).
- BODY6: normal retirement preserves unknown/empty records, exact settings and endnote parts, and their actual relationship targets after normal import/save/reopen (`BODY6.stderr:167`, `comparison.rs:32548`).
- BODY7: all four independently expected first destinations and all eight second resolutions complete. Each actual changed second comparison produces one insertion and one deletion, each second resolution returns two, retains the correct literal owner/reference custody, and genuinely compares empty against its selected independent destination (`BODY7.stderr:1253`, `BODY7.stderr:5832`, `BODY7.stderr:5833`, `comparison.rs:32696`).
- BODY9: the original mixed count six and five real Field publication roots pass. Its independent partial arm resolves five, retains revision 300 and endpoints, then resolves one and retires endpoints (`BODY9.stderr:267`, `BODY9.stderr:574`).

All eight passing bodies have the actual exact selected test and one-pass/zero-fail footer in their separate stdout streams. Their credit survives BODY8's fixture failure. BODY8 is not semantic RED and the whole cohort is not GREEN. Previous primary/unsafe/selector and marked-preservation epochs remain separately applicable under unchanged functions and production, without a replay claim. Full working microscope, scoped gates, meaningful faults, installed/CLI, contributor/native deletion and all final riders remain pending. This review neither changes production nor creates new Source authority.

END. Review-only lease released.
