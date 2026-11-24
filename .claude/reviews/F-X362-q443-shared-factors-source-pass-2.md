# F-X362 Q443 shared factors source pass 2

Defects: 0. Smells: 0. Nitpicks: 0.

## Scope and independence

Independent finite assessment of Root's Q498 test-only ownership repair. I did not author the new statement or Ruby's original source/test. Earlier sourcepass1 did not identify the subsequently observed E0382, so its clean assessment is not compiled-ownership evidence. This pass assesses the actual corrected statement and protections, not confirmation of pass1 or reapproval of unchanged production factors.

Read HND first, complete repair/diffs/PINS/PROTECTION, failed-check handover/diagnostic and relevant frozen producer/consumer source. All nine members authenticate under manifest5ea04335d841ad72b001201907b0b02c8681c05623f40c8518487a1bfb1628bf. All five reference pins match. Current sole F362 authenticates fdb79655a80a074ff8cea9169ae778134d4e9f6d41f5b6f21c3770712da4e213. The original20 source members and failed9 runtime members remain immutable and authenticate. The fresh report path was absent and untracked.

## Actual assessment

The original check70739/d968b9 is an actual compile failure, not semantic RED. The compiler identifies plan.emit_in consuming the owned RootAttributePlan, followed by the new test borrowing that moved value for merge_run_root. See .claude/scratch/F-X362-q443-shared-factors-run-20261121/CHECK-ACTUAL.json:5 and its frozen text.rs:52059 through :52062.

The replacement obtains the encoded record through a second genuine RootAttributePlan::read on the same real element/bindings, then consumes only that second plan through emit_in. The original plan remains available for both the ordinary decoded merge and later explicit decoded merge, whose receivers are borrowed. No Clone/Copy, fake record, production ownership change, new API or production reparse is added. The extra real test-setup allocation/read is explicit and does not claim production work neutrality. See .claude/scratch/F-X362-q498-test-plan-ownership-source-revision2-20261121/prepared-text.rs:52059 through :52084.

I verified exact one-statement replacement and its inverse, and independently matched both complete directional diffs to the full images. The entire production prefix and every assertion line are byte-identical. Inputs, ordinary/explicit consumers, unrelated controls and expected values are unchanged. The5567 ordered membership/modes are retained, with only text changed from f77c7b53b970d68ff13366147ce2158376c7f19b17e80e9da52254ee4c17765b to d8bb5171d99ac34dbafb14583e2a60f82297c6121a237b051764dc639874e3fd. All other5566 rows are exact, including lower document0b43b4d6110a8fcbb3fcdb4e0f79076fb17a4b3739178df24d8c16024a81b951.

## Disposition

Defects: 0. Smells: 0. Nitpicks: 0. The actual moved-value source cause is addressed in this finite test setup. No successful recheck, strict build, test compile or semantic body is inferred. Root still owns separate overlay/execution selection, with all unchanged factor and broader source/funding/provider/formal/final gates retained. Only this report was written. No source/scratch/shared/live/target/Rust/formatter/controller/process/probe or new execution occurred. End of pass.
