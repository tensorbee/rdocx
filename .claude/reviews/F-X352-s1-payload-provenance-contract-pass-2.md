# F352 S1 payload provenance contract pass 2

Independent finite assessment of Root's Q517 correction. **Defects: 0. Smells: 0. Nitpicks: 0.** I authored adjacent envelope support and the original D1 review, not this correction. The unaffected original assessment is retained without a new whole-contract verdict.

## Authentication and exact delta

Read revision2 HND first, complete corrected CONTRACT/PINS and original D1. Corrected CONTRACT is23483 bytes, SHA256e8de0f59017b5076af59244aee09ee2e1d61d36b9158286c8ab1238ac12f6c39. All four source pins, seven reference pins and both output pins match. The original22588-byte contract and ended pass1 remain unchanged. Source/census inventories are identical to the original assessed packet.

The full text difference contains only the helper's third input replacement, its exact scalar-capture/late-calculation explanation and the appended Q517 disposition. The generated-owner factory, inventory, conservative retention, zero-only Result and NONZERO section/placement STOP are otherwise byte-exact.

C denotes `.claude/scratch/F-X352-q517-payload-provenance-contract-revision2-20261121/CONTRACT.md`. T denotes frozen `.claude/scratch/F-X352-q506-q509-strict-source-revision2-20261121/prepared/crates/rdocx/src/template.rs`.

## Q517 ownership correction

C:89-97 changes the four-input helper from borrowed whole output to actual `output_len: usize`. It explicitly captures `output.raw.len()` before either branch consumes fields, and the Copy retained_item flag if needed. These scalar reads neither move nor prolong the Vec, borrow a consumed Replay, allocate, compute successful geometry or add a Result.

This addresses the actual byte continuation at T:2282, where output.raw moves into the existing splice. The old required-cell Result at T:2284 stays after that move, and the old successful replay construction remains the geometry-publication frontier. The helper subsequently receives current, the actual replacement range, saved length and final rendered length. It therefore no longer needs the unavailable whole-output borrow identified in pass1.

The Source branch retains its old compose/required-cell/from_source order at T:2262-2279. Saving the same successful output's scalar length adds no Source clone, repeat, finish or second operation. C:97 keeps all bounds/arithmetic checks and None fallback after old success, with no earlier omission or new error. C:188 records this finite correction without stronger S1 acceptance.

The unchanged zero-only boundary still requires genuine generated-body association, actual physical selection, zero payload and conservative no-retained contribution at its two authorized callers. Every nonzero gap, unknown association and unclosed section/placement case keeps the old path. No whitespace omission, new metadata failure policy, work refund, Source authority or provider availability is added by Q517.

## Counts and disposition

- Defects: 0.
- Smells: 0.
- Nitpicks: 0.

D1 is resolved at this proposed callable boundary. This is suitable for Root's separate bounded selection, not an implementation, compile or runtime result. Original source realization/storage controls, NONZERO gap/section acceptance and all S1 assertions remain due. Only this report was written. No source/live/target/Rust, candidate execution, controller/process/probe, network or held-tree action occurred. End of pass.
