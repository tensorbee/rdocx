# F-X344, affected composition review, pass 2

**Reviewer**: Codex agent /root/contract_334, actual nonauthor of F344 and this remediation. My already-canonical F370 implementation remains excluded. Prior independent F370 report304605e1 is consumed only as inherited evidence, with no self-review or new F370 clean claim.
**Reviewed**: D1/N1-only remediation66e5463b89101863d895aa7ec1b8c592e182a107e9c9ed9d6fd402043bfb6484 against frozen composition1. Worker work/f-x344-codex remains at composition Base/HEAD5f1c82145ab908edfe7724d7eb83722ce4229ba0. Original claim Base116b688c remains unchanged in historical evidence.
**Verdict**: 0 defects, 0 smells, 0 nitpicks. Pass1 D1 and N1 are closed for this bounded composition review. No composed-source execution, full implementation microscope, approval or LOCAL qualification is supplied.

## Defects

0 found.

D1 closed. At `crates/rdocx/src/html.rs:6834`, `:6835` and `:6836`, the new image test removes only its owned input.md and pixel.png, then uses nonrecursive remove_dir. At `crates/rdocx/tests/regression_test.rs:423812` and `:423813`, the file-route test removes only its owned input.md, then uses nonrecursive remove_dir. Both retain their existing paths, inputs, calls and assertions. Neither new path recursively deletes its temporary directory, and unexpected directory contents are no longer recursively removed. Unrelated inherited cleanup is unchanged and outside this affected audit. No actual deletion or test execution occurred during review.

## Smells

0 found.

## Nitpicks

0 found.

N1 closed. `crates/rdocx/tests/regression_test.rs:407104-407106` now describes the actual intended A12 assertions: first a bold italic, second a bold, third a plain, and no dropped exact-tag diagnostics. The literal input and existing new assertions are byte-identical. This is comment reconciliation, not runtime proof.

## Authentication and exact applicability

Read pass1 f39a37c7 and the full composition2 handover and remediation patch. Authenticated HANDOVER9258829d01ceefd1ae1fe5135537c12328429bc7df4fde57a5e67dee2acfa057 and MANIFEST8376247912e5e56e94cb253e9c35f8c7b2404b92a3b66d002fac52522c2e4353. All12 packet members match size/hash and all5048 current worker tracked inputs match FINAL-TRACKED77ddb8df78dd9b208325733b303731748fbb9adfb43a9d751e54ba83880101bc, zero mismatches. Actual working diff equals sealed COMPOSED.patch9db6e40b6f36dcf0c7bd8e8558cb134d1a33f75c280e615a137a8f0528ef419c.

Current html46940f076730cd7775d9d4e8414d4b53dbd172e2623cf7aede35ca24be9a1a1c and regression6e0223d2a741128775e72e0da0ed092579d4b52a33d790175623559ef804eecf match packet and worker. Only those two files differ from composition1's tracked catalog. Other5046 inputs remain exact, including writer9cbd2e4e, HLD10bc7c2394 and the approved plan.

Independently reversed the exact image cleanup statements and recovered the complete composition1 html file801cba3d byte-for-byte. Independently reversed the exact regression cleanup and A12 comment and recovered the complete composition1 regressionaeb6da41 byte-for-byte. The before snapshots match the prior authenticated composition1 catalog. The entire importer production prefix before its test module is independently byte-equal. These are actual full-file comparisons, not acceptance of PROOF.json booleans.

The limited delta therefore preserves all fixtures, original22800 vectors, corpus3 strict empty/provenanced-refusal classification, Native14, inherited F370 Native7/two form pins and every semantic assertion. Prior pass1's complete composition and backup/fast-forward preservation review remains applicable. No repetition of its substantive audit or self-review of F370 was needed.

## Pending boundaries and handback

Current composed-source runtime remains UNEXECUTED. Old corpus3 accepts/refusal controls and corpus2 known Q104 failures retain their source/artifact identities, without new composed GREEN. Root must separately authorize any Cargo. Actual current local cases, nine F344 mutations/restoration, strict scoped gates, full nonauthor implementation microscope and integrated genuine LOCAL qualification remain due. Full14 producers/both external readers/Native import-reexport/sample/hash49/binding/CLI/Word/schema/Source/resource/SemVer/CI/F286/RSS/fullverify/review/delivery remain pending.

Only this designated canonical report was written. No Source/fix/format/Cargo/replay/process/target/seal/progress/plan/status/approval/commit or preparation mutation occurred. Affected review ENDED and control/report ownership returned to INT.
