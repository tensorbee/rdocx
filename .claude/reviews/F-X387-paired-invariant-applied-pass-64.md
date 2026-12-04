# F-X387 fixture-only affected applied pass 64

**Reviewed**: sealed INVARIANT2B, one fixture operand, one hunk, one added line and one removed line.

**Verdict**: 0 defects, 0 smells, 0 nitpicks. Q2281's source-level argument mismatch is corrected. This affected pass reuses the unchanged production assessment from clean pass63 and is not a confirmation review or compiler/runtime result.

## Immutable basis

Read first `.claude/scratch/F-X387-Q2271-reconciliation-proposal-20261203/PAIRED-IMPLEMENTATION/INVARIANT2B/HANDOVER.md`,2103bytes, SHA256 `a35d3c207efc388868271933989354ceb5897b32ef3a81e4bbe19283b6152de7`. Independently authenticated all17 actual dictionary-manifest members,2211bytes, SHA256 `c9d5772956c84d248c9622e2b70119ba6afe74771d2ec958483151df1baf2595`, and all6 direct input pins.

The reviewed source is `.claude/scratch/F-X387-Q2271-reconciliation-proposal-20261203/PAIRED-IMPLEMENTATION/INVARIANT2B/comparison.FINAL.rs`,4724791bytes, SHA256 `bd2d315c8bd1f55358b9cf3f7d446b3547421f05704ac51c7889a199f5d36610`. Its exact before image is INVARIANT2 source4724780bytes SHA256 `8f4ef1ae0e28e6e6f35eaeb7b465de7c6df86b849065b0078739086c9c985ed5`, reviewed in clean pass63. Canonical201aa539 and the recorded worker branch/HEAD/Base remain unchanged.

## Actual operand and preservation

At `.claude/scratch/F-X387-Q2271-reconciliation-proposal-20261203/PAIRED-IMPLEMENTATION/INVARIANT2B/comparison.FINAL.rs:54182`, left is the actual original package part borrowed through `std::str::from_utf8`, hence a str slice. At the same source's line53408, the existing `replace_body_inner` takes a byte slice and the replacement str. The sole changed call at line54203 now supplies `left.as_bytes()`. It borrows the same original UTF-8 bytes without allocation, parsing, reserialization, a new source or changed expected value. The second tracked argument and all assertions remain exact.

Reversing exactly this one operand reconstructs the entire immutable8f4 before file byte-for-byte. The complete product prefix is unchanged. Every other selected body, all old291 assertions and37 existing empty Metadata initializers, and facade590b5635 with41 controls are therefore unchanged. Compared all7109 inventory rows with INVARIANT2 using actual mode bits. Only comparison.rs changed. Both stage and raw index images are byte-identical. The correction adds no production path, policy, source grant or weaker assertion.

## Evidence boundary

Read the pinned actual failed91092 BUILD diagnostic. It reports E0308 for expected byte slice versus supplied str at this call, with the existing callee signature. Its END records exactly one actual child and no case outcomes. CAT and BODY were not reached. That failed epoch remains preserved and does not qualify the corrected source.

No finding arose from the actual type operand or preservation assessment. The unchanged production Q2279/Q2280 assessment remains the ended clean pass63 result. A fresh exact Native42 build/catalogue/whole-body execution, Root ownership and fullread, actual source/predecessor guards and all wider feature/provider/resource/final obligations remain pending. This report does not predict those outcomes.

## Counts and boundary

- Defects: 0.
- Smells: 0.
- Nitpicks: 0.

Only this review file was written. No source, progress, canonical, tracker, status, Rust, Cargo, runtime, formatter, controller, target, process, held worktree or F358 action occurred. No additional confirmation pass is required. END.
