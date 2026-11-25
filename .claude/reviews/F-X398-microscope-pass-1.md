# F-X398, microscope, pass 1

**Reviewed**: immutable full working snapshot, seven changed files, 8294 additions and 498 deletions against Base `b83aab4b3b83277147d55fbf47c0a7b3e4cd7f2b`.

**Verdict**: 1 defect, 0 smells, 0 nitpicks. Remediation and another full microscope pass are required.

## Identity and scope

The review read HANDOVER first and authenticated all 34 ordinary members of `F-X398-full-working-source1-20261125`. MANIFEST SHA-256 is `2124cf61081301fe29c1b588a555cb72cd5f086bc406dfa768da9d4ee26ae544`. The reviewed comparison image is `7f4767904bb9bc77a49ea0dddae5cecc114582a8774de72ddcb9177d62a98d95`. Citations below refer to the snapshot's complete current images, using their repository paths. Contract citations refer to its canonical `contract/F-X398-design.md`, including Q1022 and Q1023, rather than the older worker-local plan.

The seven-file diff includes the exact integrated F397 Native, PPr and RPr donor images. Their whole-file hashes are respectively `b128429f7dfafbcf39b737f9dff8aa1fb1cc31527ae30928d07596bcf6efe136`, `4e645b83087dff37d1eba82fee9a0bd2c6fab82a1679f272224e4e385cb561be` and `76a719e21b7e6433d0031b21e76288aec2dae054bdb275441b497f646748ed58`. The snapshot records their exact equality with integrated `707843d7` and captured canonical HEAD `16d6dade6b30aa5e22dd9d638cfd020480e3f6a1`. These are an explicitly approved forward composition into the unchanged worker Base. They are not F398-authored repairs. Earlier independent donor review is consumed only for those exact images and its original scope. This pass examines their compatibility with the F398 consumers and makes no new F397 completion claim.

The audit used only the immutable snapshot for source inspection. It made no product, test, HLD, progress or runtime changes and ran no Cargo or product executable.

## Defects

### D1, ordinary terminal Whole marking leaves prior body and control leaf ranges stale

`crates/rdocx/src/comparison.rs:12917`
`crates/rdocx/src/comparison.rs:21901`
`crates/rdocx/src/comparison.rs:22049`

An already-emitted paired paragraph can own genuine protected scalar publications before an ordinary carried Whole range at the end of a body or block control. Marking that paragraph's paragraph mark changes bytes before those scalar leaves. The ordinary terminal branches mutate its serialized output but leave its previously recorded leaf ranges unchanged.

In the body insertion branch, `mark_previous_paragraph` mutates the prior output at lines 12917 through 12920. The analogous deletion branch does so at lines 12781 through 12784. `mark_previous_paragraph` closes the actual paragraph and inserts or expands its `pPr` at lines 15154 through 15192. The prior publications were already detached into `owner_leaves` at line 12977. Neither ordinary branch applies the resulting within-owner displacement. Final concatenation at lines 12979 through 13018 only transports those unchanged relative ranges by their owner's outer position. The new mixed moved-prefix branch explicitly proves the prior suffix and shifts its ranges at lines 12877 through 12909, but the ordinary terminal path bypasses that repair.

The block-control branch has the same omission. Its deletion and insertion paths call `mark_previous_paragraph` at lines 21901 through 21903 and 21961 through 21963. The prior owner's slice and actual slot were already captured by `child_offsets.push` at line 22028. The final calculation at lines 22049 through 22059 adds the lengths of entries strictly before that slot. It correctly accounts for finalized preceding entries and whitespace, but cannot account for a new prefix inside the leaf-owning entry itself. The existing cell path demonstrates the necessary distinction: `mark_previous_cell_paragraph` verifies the unchanged actual tail and applies its measured within-owner shift at lines 21167 through 21214.

The source-admitted discriminator is a normally parsed protected-residual prior paragraph with equal attributed paragraph content but a real one-run versus two-run partition, followed by an ordinary complete TOC tail that differs between the inputs. Keep the existing normal classifier, same-key source registration and actual fragment producer. Unlike the current mixed terminal body case, it needs no crossing moved prefix. The corresponding block-control case places that same genuinely paired prior owner before the terminal Whole tail without a table barrier. The prior owner's unchanged paragraph signature keeps it outside the changed Whole group while its real run partition can produce protected leaves, as the existing body regression qualifies at lines 28348 through 28552. Normal source registration and the actual leaf producer are present at lines 12444 through 12458 and 13919 onward. This requires neither a fabricated Source record nor Native saving of unsupported foreign Text metadata.

The resulting scalar ranges are behind their actual bytes by the newly inserted prefix length. Even where a later guard refuses the candidate, the successful internal publication does not satisfy its offset contract. The governing contract requires transport after all previous-mark mutations and preservation of unrelated leaf vectors in `contract/F-X398-design.md:175` and `contract/F-X398-design.md:185`. The new HLD statement also promises property-prefix transport in `docs/hld/12-testing-strategy.md:1661`.

The current nested positive does not cover this mutation. Its actual before owner and Whole range are separated by a retained table, with another table and a later paragraph after the Whole range at lines 28877 through 28898. Its passing before/later leaf assertions therefore remain valid evidence for final-slot transport, without proving terminal within-owner prefix transport. The current prior-body case covers the moved-prefix repair, its pure-move contrast and a nonterminal contrast at lines 28343 through 28645. Those passed scopes are preserved.

Recommendation: close the measured within-owner transport for the existing ordinary selected Whole terminal branches in both builders. Prove that the entire observed leaf suffix remains identical before shifting its actual owner records, and retain refusal if that proof fails. Add genuine normally qualified body and block-control terminal discriminators, in both relevant insertion and deletion directions, with nonempty actual owner-filtered leaves, same-byte wrapped ranges, payload and scalar checks. Preserve the existing move, None, nested whitespace and public lifecycle controls. This is a static source finding. This pass did not execute the proposed discriminators or claim a new runtime failure.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Aspect results

- Correctness and contract: D1. The other examined paths retain actual source selection, complete physical group coverage, ordinary versus synthetic owner separation, successful producer receipts and current child custody. Relevant implementations are `crates/rdocx/src/comparison.rs:19530`, `crates/rdocx/src/comparison.rs:19667`, `crates/rdocx/src/comparison.rs:20083` and `crates/rdocx/src/comparison.rs:20209`.
- Panics: no additional finding. The changed ledger and receipt consumers were checked for source/staged range origin, checked offset composition, bounded vector access and successful-tail validation. D1 concerns stale valid ranges, rather than a separately established panic.
- OOXML: no additional finding. The audit followed expanded names, source descriptor and opaque attribute qualification, recognized MC/XSI tokens, absent defaults, local shadows, current child before/after meaning checks, exact non-opening bytes and schema-ordered paragraph marks. The literal acceptance guard and conservative source refusals remain in place. See `crates/rdocx/src/comparison.rs:3571`, `crates/rdocx/src/comparison.rs:19904`, `crates/rdocx/src/comparison.rs:20310` and `crates/rdocx/src/comparison.rs:15215`.
- Tests: D1 identifies a finite caller combination absent from the supplied positives. No separate equivalent or output-derived-oracle finding was established. The lifecycle baseline comes from independent input archives at `crates/rdocx/src/comparison.rs:43194`. Actual direct-root receipt observations are compared with the observation-disabled output and remain unpublished after a later callback error at `crates/rdocx/src/revision.rs:4930` and `crates/rdocx/src/revision.rs:4992`.
- Structure: no finding. The new concrete stage, physical group and namespace-use records carry distinct data consumed by the existing publishers. No new trait, generic parameter, public API, forwarding wrapper, feature flag, crate or module was introduced by F398.

## Acceptance evidence and remaining gates

The immutable EVIDENCE-INDEX records exact, bounded reuse rather than a universal pass. The two current focused bodies have the Green33 packet reference `b16900b27d6828a110b037f8815b696d1a04fbb1ce905a75e11741a429135a31`. Before this report ended, INT separately confirmed all 33 members, five launch joins and 16 markers against the current source13. This audit inspected the current private residual and complementary public assertions without opening a live worker or independently rerunning them. The current terminal-cache body's four policy rows retain the separate `c7c94672` packet scope. The seven older passed bodies, eight public alias lifecycle rows, seven helper-domain modes and actual lifecycle exports retain only their recorded source applicability. Historical failed bodies remain failed historical evidence.

| Criteria | Source and evidence assessment |
|---|---|
| A1 and A2 | Distinct live-presaved and same-buffer-reopened cohorts and the attributed original refusal remain in the record. Actual source and staged strings, rather than model equality, govern restoration. |
| A3 and A4 | Current tests independently resolve both policies, inspect retained fields, shell and relationship ownership, save and reopen, and compare to independent policy baselines with no revisions. The recorded passing rows do not replace final native qualification. |
| A5 | Namespace and opaque-shell primitives, helper-domain controls and public alias rows retain separate qualification. Root or child meaning changes cannot be excused by parseability alone. |
| A6 | Body, cell and block-control hooks retain actual output slots and receiving scopes. D1 prevents closure of the complete property-prefix offset obligation. |
| A7 | Immediate package/model/handle state and held/source/error-priority controls remain explicit. No refusal is substituted for a required positive. |
| A8 | Meaningful mutants and strict scoped verification are pending. This full pass is not clean. HLD reconciliation after remediation and integrated final riders remain required. |

No native Word session, independent schema/oracle run, final hash49/workspace/SemVer/public/hosted CI union or final feature acceptance is claimed. Pending required work is not an additional manufactured defect.

END OF PASS. Return to INT for finding registration and a separate remediation phase.
