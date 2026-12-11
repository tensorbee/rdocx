# F-X398 receipt source pass 1

Review mode: independent affected source and ended evidence assessment. END.

## Findings

- Defects: 0.
- Smells: 0.
- Nitpicks: 0.

## Scope and authenticated inputs

Reviewed the immutable `F-X398-receipt-source1-20261125` packet in the active F398 worker. Its manifest SHA-256 is `2501673e3f0b9c3f972d4db354dc58d2551ee30e0b880d738770f92900941fc0`. All eight ordinary members authenticate. Complete forward and inverse application reproduces both full revision and comparison snapshots exactly.

The fixed revision snapshot is `e38a9f33fdc2565494266b2335f82831a72e17dbc5b6aef7ce303f03285f41cf`. The fixed comparison snapshot is `7e576bac4c5840f76b44bad8de1a384b9eca29b92bb8b6f1cfa4f294f9bac089`. Citations below refer to these sealed files, not a later live implementation.

## Source assessment

The existing tracked publisher adds an optional fifth operand without a public API addition. Receipt eligibility requires the actual parsed child to be Word-qualified, named hyperlink, and directly parented by the selected paragraph. The output start is captured immediately before copying that child's actual opening header. The corresponding frame records its output end only after copying its own closing bytes. Checked subtraction removes the synthetic document prefix from the actual input owner range. Nested hyperlinks beneath a Field or control cannot satisfy the direct-parent test. Existing nested-hyperlink and empty-wrapper refusals remain before the new observation. See `F-X398-receipt-source1-20261125/fixed-revision.rs:1231`, `:1321`, `:1351`, and `:1366`.

Completed observations accumulate locally and extend the caller's vector only after the traversal succeeds. A callback error after an earlier completed hyperlink cannot expose that earlier local record. With None, no receipt range is constructed or published, and the old traversal, callback order and returned text remain intact. See `F-X398-receipt-source1-20261125/fixed-revision.rs:1330` and `:1496`.

The four production comparison call sites explicitly pass None, as do the six preexisting revision test call sites. The comparison changes are limited to this argument adaptation. See `F-X398-receipt-source1-20261125/FORWARD.diff:1` and the complete authenticated comparison forward/inverse equation.

The new test uses two byte-equal direct hyperlink roots at different input positions, checks distinct output intervals and actual emitted revision children, excludes a nested Field hyperlink, compares the entire None output, and verifies that a later callback failure leaves an initially populated caller vector unchanged. This exercises occurrence and publication behavior rather than treating literal equality as origin. See `F-X398-receipt-source1-20261125/fixed-revision.rs:4929`.

## Actual evidence and limits

Authenticated all six ordinary check members under manifest `0cacaf0f3deaf4a209ff3bebd94b28b44edcefa66da366e5d8eacc1c17302515` and all 26 ordinary test members under manifest `2dfca4350644f4cbeda7741b408c841e45c328c81ac002a87f57a5dceebd4ac0`. Ended requests, results, positive exact discovery records and raw streams support CHECK exit 0, fresh Native LIB build exit 0, the new receipt body PASS, and the existing carried-simple-field custody control PASS. The recorded source guards bind these executions to the reviewed epoch. The requests record the pinned toolchain, unique target, locked offline jobs-2 configuration, stack setting and all eight wrapper/compiler/flag variables cleared. Artifact descriptors were consumed as ordinary data. No executable was opened or executed by this review.

This is a partial receipt producer assessment. It does not establish the grouped ledger, namespace analyzer, three hooks, complete comparison repair, or full F398 acceptance. Those remain explicit implementation work. The original cohort failure is baseline evidence and is not relabeled fixed. Full remaining contract coverage, scoped completion, independent full microscope, native and final reader union, hash49, whole verification, policy and SemVer debt remain pending. No Source authority or ownership permission follows from these positional receipts.
