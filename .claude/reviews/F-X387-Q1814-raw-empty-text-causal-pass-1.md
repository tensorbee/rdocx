# F-X387 Q1814 raw Empty-t causal review, pass 1

Verdict: 1 defect in the test premise, 0 established product defects, 0 smells, 0 nitpicks. Reuse Q1814. The actual failure does not qualify a product semantic RED.

## Bound evidence

The Source56 packet remains authenticated by its 25-member manifest `b1c170fb87fb801b51381cac1f00017b402c31c3c88ddd20da9ecd5992cb6aff`. The immutable comparison image is `.claude/scratch/F-X387-Q1807-Q1809-source56-20261201/AFTER-comparison.rs`, SHA-256 `874e0018d3bbdc34477dfb96881122346e9518fc627e69610b4083f76d82fcea`. Its operative canonical contract remains `bf42839acb1be91830c4b8955a212f7daabd353398bd225e643ba24701b4d31d`.

All 39 members of `.claude/scratch/F-X387-Source56-native-preparation1-20261201/EXECUTION-MANIFEST.json` authenticate against `20d55e79706cb506d5d6304ea8c92d08c0bbcc23f07df6f2c2c880f2a73d9fb6`, including the copied artifact. The actual owned session 15400 was waited with outer exit 1. All five children ended with qualified guards: build 0, two catalogues 0, fragment 101, independent work body 0. The artifact is the fresh current seven-feature Native test library, 240749064 bytes, SHA-256 `c47fc8e8ff62d4cbd1322c657a0ee3acfadd7de919acf3b723e122c93562c906`. No target or executable was queried or run by this review.

The first actual fragment failure is precisely the display Some assertion at line 50748, preserved in `.claude/scratch/F-X387-Source56-native-preparation1-20261201/BODY1.stderr:2`. The preceding checks on the first loop operand establish one actual typed Run with empty content, no modeled properties and one retained raw `<w:t/>` fragment. The later incomplete/slot assertions, second operand loop assertions, empty-text inequalities and remaining public tails are unvisited. The independent work test actually passed with zero ignored tests. It does not visit those fragment tails.

## D1. Q1814: raw Empty-t is incorrectly required to have an editing display

The fixture explicitly preserves raw self-closing text within a real typed Run, rather than creating a CT_Text slot, at `.claude/scratch/F-X387-Q1807-Q1809-source56-20261201/AFTER-comparison.rs:50728`. Its actual reached model assertions agree with that representation. Nevertheless line 50748 demands `display.is_some()`.

That demand contradicts the operative Q1795 mechanism. `.claude/plans/F-X387-design.md:9293` allows a self-closing t retained as raw to contribute only a readonly known-empty boundary, validating its actual Run and raw ordinal without consuming editable cursors. The contract at line 9311 explicitly forbids advancing segment, setting display or changing pending to publish these facts. Raw display remains None/incomplete, while an independently qualified readonly observation may be Some. The mandatory raw-versus-paired distinction at line 9480 preserves those different editing states.

The actual source implements that separation. `FieldDisplayModelRun::of` derives typed slots solely from real Run content and raw correspondence from retained raw positions at `.claude/scratch/F-X387-Q1807-Q1809-source56-20261201/AFTER-comparison.rs:11880`. `FieldDisplayCapture::slot` at line 16515 binds the real Run, then requires an actual typed slot. This input has none. The event path at line 19114 therefore marks capture pending rather than manufacturing a slot, and cannot consume a typed zero-text semantic row. The ordinary editing display install still requires `segment == self.segments.len()` at line 19414. Its failure does not remove the separately implemented readonly publication gate at line 19444.

The same unsupported assertion was already present at `.claude/scratch/F-X387-Q1794-source54-20261201/AFTER-comparison.rs:49709`. Source56 preserved it rather than introducing a new production completion regression. No historical runtime success at that assertion is inferred. Its earlier presence does not override the later explicit Q1795 separation contract.

## Bounded next normal phase

Correct this exact setup oracle to require the real raw editing state: display None, incomplete source capture and no editing slots. Retain both original raw literals, their actual typed-Run/raw-fragment provenance checks and both strict presence inequalities. Independently require the actual readonly EmptyText kind, count, properties presence and current Run/raw correspondence before attributing a later inequality result to the new channel. This correction must not force Some, synthesize CT_Text, consume raw or typed cursors, renew Source, or change the global None fallback.

That is a prospective test-only correction requiring separate authorization and review. The current failure neither proves nor disproves the unvisited readonly fact and strict inequality assertions. Those outcomes must be captured honestly after the unsupported editing premise is corrected. No new production rejection or qualification expansion is supported by this evidence.

No source, test, progress, plan or runtime change was made. End of review.
