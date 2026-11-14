# F-X329 design contract review, pass 4

Confirmation review of `F-X329-design.md` draft revision 4, sha256 624bcdd0008699e300b371d52b6375469a6f9848492a119f742cb865483009f6, prototype diff `DESIGN/proto/f329r5-proto.diff` (2c4996f6), against pass 3 (`F-X329-design-contract-pass-3.md`, sha256 d3b0f457, closed with four nitpicks). The reviewer is not the author. As the INT asked, this pass checks the four pass 3 nitpicks and looks only for findings that revision 4 introduced. Every `plan:N` below is a revision 4 line. `DESIGN/` is `~/rdocx-temp-custody-20261112/s961-f320-f329-design-1`.

## Verdict

Closed. No Defect, no Smell, one Nitpick. Every pass 3 nitpick is closed, and revision 4 introduced nothing else.

## Pin and source verification

- Canonical is a6ab74da. Since b4cfc02f it integrated F-X330 and F-X332, which touch `rdocx-html` and `crates/rdocx/tests/regression_test.rs` only. `field.rs` 85c4d0b7, `template.rs` c0aacb25, `document.rs` 1cea5d93 and `integration_test.rs` a244bdbd are unchanged, so every source citation holds.
- The revision 4 prototype matches `DESIGN/logs/r5-fx329-proto-shas.txt`: `field.f329r4.rs` d5a63ef3, `template.f329r5.rs` 0d921c70, `document.f329r2.rs` b2c30bfb. The only source change from revision 3 is `holds_field_element` in `template.rs` and its call. `r5-f329-proto-hash-harness.log` matched 49 entries.

## Runs made for this pass

One `git archive a6ab74da` export at `/private/tmp/s961-f320-329-cp4-export` with its own target `/private/tmp/s961-f320-329-cp4-target`, toolchain 1.97.1, `--locked --offline --jobs 2`, `RUST_MIN_STACK=8388608`, shared with the F-X320 pass and removed with `rm -r` at 2026-11-14T00:09:30Z. `DESIGN/probes/fx329_probe_r5.rs` ran as an extra integration binary on the predecessor and on revision 4. Every leg equals `r5-fx329-base-run1.log` and `r5-fx329-proto-run1.log` respectively (`legdiff.py` reports no difference).
- G2, `{{ title }}` beside the literal text `instrText fldSimple`, renders 5 on the versioned and formatter routes on revision 4, against 3 on the predecessor.
- G4, `{{ title }}` beside a `PAGE` simple field in a copied footer paragraph, refuses with the named template error on revision 4, against a render of 3 with a dangling REF on the predecessor.

## Pass 3 nitpicks

| Nitpick | Status | Evidence |
|---|---|---|
| 1, name F-X333 | Closed. F-X333 and Q-S961-INT-45 are named wherever the follow-up appears, and Q-F329-3 is answered | plan:13, Residual refusal, A12, HLD impact, Q-F329-3 |
| 2, cite the current diff | Closed. `f329r5-proto.diff` with its three bases | plan:14, Approach |
| 3, element match instead of bytes | Closed. `holds_field_element` reads start and empty tags with `quick_xml` and matches local name `fldSimple` or `instrText` with the Word namespace, from the element's own declaration or the item scope, or an unresolved prefix. A21 (G2) renders, and M12, the byte match restored, is RED on A21's two legs only (`r5-fx329-mutant-M12-byte-match.log`). G4 is in A12, and M11 now also kills G4 | plan:15, Residual refusal, A12, A21, C13, M11, M12 |
| 4, HLD 10 wording | Closed. "a scalar tag and a field instruction or simple field" | plan:16, HLD impact |

## Nitpicks

- `DESIGN/proto/template.f329r5.rs`, `holds_field_element`. A prefix is resolved from the field element's own declarations and then from the item's scope. A declaration on an element between them, such as a `w:r` inside the paragraph that rebinds the prefix, is not seen. A Word producer does not write that. If one did, the check could misjudge in either direction: it could refuse a paragraph it should render, or let the internal ledger refusal through. Both outcomes are atomic. Record the limit in the function comment, or resolve through the reader's nesting.

## Not found

- Mutant kill sets. M1 to M12 in `r5-fx329-mutant-*.log` change the legs plan:231 names. M1 and M2 also change G2 and G4, M11 adds G4 and M12 changes only A21.
- Whole binaries, as recorded: `r5-f329-proto-regression-full.outcomes` and `r5-f329-proto-integration-full.outcomes` carry the predecessor's outcomes.
- Nothing else changed in revision 4's source, so the pass 3 "Not found" list still holds.

Verdict: approve
